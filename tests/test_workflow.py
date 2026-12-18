"""Acceptance checks for the two workbook shapes and both Word forms."""

from copy import deepcopy
import json
from pathlib import Path
import subprocess
import sys
from tempfile import TemporaryDirectory
import unittest

from docx import Document
from docx.oxml.ns import qn
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))

from preflight import preflight
from schema import META_LABELS
from word_output import render_letter

FIXTURES = ROOT / "tests" / "fixtures"
SPLIT = FIXTURES / "分表结构.xlsx"
FLAT = FIXTURES / "合并明细.xlsx"
FORM = ROOT / "templates" / "函证基本信息补充表.xlsx"
ANSWERS = json.loads((FIXTURES / "虚构确认记录.json").read_text(encoding="utf-8"))


def signature(letter):
    return letter["meta"], {
        code: (item["status"], item["rows"]) for code, item in letter["items"].items()
    }


def edit_copy(path, destination, callback):
    workbook = load_workbook(path)
    try:
        callback(workbook)
        workbook.save(destination)
    finally:
        workbook.close()
    return destination


class WorkflowTest(unittest.TestCase):
    def test_originals_have_same_output_for_both_formats(self):
        with TemporaryDirectory() as temp:
            for format_no in (1, 2):
                reports = [preflight([p], format_no, answers=ANSWERS) for p in (SPLIT, FLAT)]
                for report in reports:
                    self.assertFalse(report["issues"])
                    self.assertEqual([r["status"] for r in report["letters"]], ["可生成", "可生成"])
                self.assertEqual(
                    [signature(letter) for letter in reports[0]["letters"]],
                    [signature(letter) for letter in reports[1]["letters"]],
                )
                for index, (a, b) in enumerate(zip(reports[0]["letters"], reports[1]["letters"], strict=True)):
                    documents = []
                    for suffix, letter in enumerate((a, b)):
                        path = Path(temp) / f"f{format_no}-{index}-{suffix}.docx"
                        render_letter(letter, format_no, path, demo=True)
                        documents.append(Document(path))
                    self.assertEqual(documents[0].element.body.xml, documents[1].element.body.xml)

    def test_blank_supplement_then_filled_sheet(self):
        report = preflight([SPLIT], 1, FORM)
        self.assertEqual(len(report["letters"]), 2)
        self.assertTrue(all(l["status"] == "待补或确认" for l in report["letters"]))
        self.assertTrue(any("联系人" in i["message"] for i in report["letters"][0]["issues"]))
        def fill(workbook):
            sheet = workbook.active
            for field, value in ANSWERS["project"].items():
                row = next(c.row for c in sheet["A"] if c.value == META_LABELS[field])
                self.assertEqual(sheet.cell(row, 2).number_format, "@")
                self.assertIsNone(sheet.cell(row, 2).value)
                sheet.cell(row, 2).value = value
        with TemporaryDirectory() as temp:
            filled = edit_copy(FORM, Path(temp) / "补充表.xlsx", fill)
            report = preflight([SPLIT], 1, filled)
            self.assertEqual([l["status"] for l in report["letters"]], ["可生成", "可生成"])
            self.assertTrue(report["letters"][0]["sources"]["contact"][0].startswith("补充表.xlsx::"))

    def test_unknown_amount_mapping_and_row_supplement(self):
        def change(workbook):
            sheet = workbook["合并明细"]
            self.assertEqual(sheet["I4"].value, "原币余额")
            sheet["I4"] = "期末余额"
            sheet["H5"] = None
        with TemporaryDirectory() as temp:
            workbook = edit_copy(FLAT, Path(temp) / "待确认.xlsx", change)
            report = preflight([workbook], 1, answers=ANSWERS)
            self.assertTrue(any("未标明金额口径" in i["message"] for i in report["letters"][0]["issues"]))
            confirmed = deepcopy(ANSWERS)
            confirmed["mappings"] = {"待确认.xlsx::合并明细": {"row": 4, "columns": {"I": "amount"}}}
            confirmed["rows"] = {"待确认.xlsx::合并明细!5": {"currency": "CNY"}}
            resolved = preflight([workbook], 1, answers=confirmed)
            self.assertFalse(resolved["issues"])
            self.assertEqual([x["status"] for x in resolved["letters"]], ["可生成", "可生成"])
            self.assertIn("用户确认", resolved["letters"][0]["items"]["1"]["sources"][0][2])

    def test_unmatched_record_does_not_disappear(self):
        def change(workbook):
            sheet = workbook["发函科目清单"]
            sheet["A5"], sheet["B5"] = "DEMO-003", "IDX-03"
            for col in ("C", "D", "E", "G", "H", "L", "M"):
                sheet[f"{col}5"] = sheet[f"{col}3"].value
            sheet["M5"] = "1"
        with TemporaryDirectory() as temp:
            workbook = edit_copy(SPLIT, Path(temp) / "缺少明细.xlsx", change)
            report = preflight([workbook], 1, answers=ANSWERS)
            self.assertEqual(len(report["letters"]), 3)
            self.assertEqual(report["letters"][-1]["meta"]["number"], "DEMO-003")
            self.assertEqual(report["letters"][-1]["status"], "待补或确认")
            self.assertIn("缺明细", str(report["letters"][-1]["issues"]))
            output = Path(temp) / "word"
            result = subprocess.run([sys.executable, "-B", str(ROOT / "scripts" / "run_pipeline.py"), "generate",
                                     "--excel", str(workbook), "--format", "1", "--answers",
                                     str(FIXTURES / "虚构确认记录.json"), "--out-dir", str(output)],
                                    capture_output=True, text=True)
            self.assertEqual(result.returncode, 2, result.stderr + result.stdout)
            self.assertEqual({f.name for f in output.glob("*.docx")}, {"DEMO-001.docx", "DEMO-002.docx"})

    def test_mismatched_index_and_number_blocks_affected_letters(self):
        def change(workbook):
            sheet = workbook["1.银行存款"]
            sheet["A3"] = "DEMO-002"
        with TemporaryDirectory() as temp:
            workbook = edit_copy(SPLIT, Path(temp) / "索引冲突.xlsx", change)
            report = preflight([workbook], 1, answers=ANSWERS)
            self.assertEqual(len(report["letters"]), 2)
            for letter in report["letters"]:
                self.assertTrue(any("无法唯一匹配" in x["message"] for x in letter["issues"]))
                self.assertEqual(letter["status"], "待补或确认")

    def test_duplicate_numbers_block_both(self):
        with TemporaryDirectory() as temp:
            duplicate = edit_copy(SPLIT, Path(temp) / "重复工作簿.xlsx", lambda _: None)
            report = preflight([SPLIT, duplicate], 1, answers=ANSWERS)
            self.assertEqual(len(report["letters"]), 4)
            self.assertTrue(all(any("编号重复" in i["message"] for i in x["issues"]) for x in report["letters"]))

    def test_legacy_loan_alias_is_resolved_before_classifying_blank_rows(self):
        def change(workbook):
            ledger = workbook["发函科目清单"]
            for row in (3, 4):
                ledger[f"M{row}"] = None
                ledger[f"N{row}"] = None
            loans = workbook["2.银行借款"]
            columns = {c.value: c.column for c in loans[1]}
            account = columns["bankAccount"]
            loans.cell(3, columns["isBlankContent"], "是")
            loans.append([c.value for c in loans[3]])
            loans.cell(4, account, "00000000000000000999")
            loans.cell(4, columns["requestAmount"], 0)
            for field in ("borrowingDate", "maturityDate", "interestRate"):
                loans.cell(4, columns[field]).value = None
            placeholders = workbook.create_sheet("6.担保(1)")
            placeholders.append(["confirmationNumber", "serialNumber", "isBlankContent", "requestAmount"])
            placeholders.append(["编号", "索引号", "是否填充无", "金额"])
            placeholders.append(["DEMO-001", "IDX-01", "是", 0])
        with TemporaryDirectory() as temp:
            workbook = edit_copy(SPLIT, Path(temp) / "复现借款.xlsx", change)
            for format_no in (1, 2):
                result = preflight([workbook], format_no, answers=ANSWERS)
                first = result["letters"][0]
                self.assertEqual(first["items"]["2"]["source_row_count"], 2)
                self.assertEqual(first["items"]["6a"]["placeholder_row_count"], 1)
                self.assertEqual(first["items"]["6a"]["status"], "unconfirmed")
                self.assertEqual(first["items"]["6a"]["rows"], [])
                self.assertTrue(any("金额为零" in x["message"] for x in first["issues"]))
                self.assertFalse(any("担保已选" in x["message"] for x in first["issues"]))
            answers = deepcopy(ANSWERS)
            answers["letters"] = {"DEMO-001": {"scope": ["2"]}}
            answers["rows"] = {"复现借款.xlsx::2.银行借款!4": {"disposition": "exclude"}}
            first = preflight([workbook], 1, answers=answers)["letters"][0]
            self.assertEqual(first["status"], "可生成")
            self.assertEqual(first["items"]["2"]["source_row_count"], 1)
            self.assertNotIn("6a", first["out_of_scope_rows"])

    def test_legacy_example_and_candidate_roles(self):
        def change(workbook):
            sheet = workbook["发函科目清单"]
            sheet["C2"], sheet["D2"] = "日期（必填）", "日期（必填）"
            sheet.insert_rows(3)
            sample = ("示例编号", "示例索引", "函证起始日期", "函证截止日期",
                      "银行名称", "扣款行", "授权账号", "公司名称")
            for col, value in enumerate(sample, 1):
                sheet.cell(3, col).value = value
            sheet["J4"] = "010-00000099"
            sheet["K4"] = "sample@example.invalid"
        with TemporaryDirectory() as temp:
            workbook = edit_copy(SPLIT, Path(temp) / "复现示例行.xlsx", change)
            report = preflight([workbook], 2)
            self.assertEqual(len(report["letters"]), 2)
            row = report["tables"][0]["skipped_rows"][0]
            self.assertTrue(row["source"].endswith("!3"))
            first = report["letters"][0]
            self.assertNotIn("base_date", first["meta"])
            self.assertNotIn("phone", first["meta"])
            self.assertNotIn("email", first["meta"])
            self.assertTrue(any(i["sources"] == ["复现示例行.xlsx::发函科目清单!D4"] for i in first["issues"]))
            self.assertTrue(any(i["sources"] == ["复现示例行.xlsx::发函科目清单!K4"] for i in first["issues"]))

    def test_scope_only_format_two_and_response_area(self):
        def change(workbook):
            for title in ("1.银行存款", "2.银行借款"):
                sheet = workbook[title]
                for c in sheet["D"][2:]:
                    c.value = None
            workbook.remove(workbook["3.注销的银行存款账户"])
        with TemporaryDirectory() as temp:
            workbook = edit_copy(SPLIT, Path(temp) / "仅范围.xlsx", change)
            self.assertEqual(preflight([workbook], 1, answers=ANSWERS)["letters"][0]["status"], "待补或确认")
            letter = preflight([workbook], 2, answers=ANSWERS)["letters"][0]
            self.assertEqual(letter["status"], "可生成", letter["issues"])
            path = Path(temp) / "范围.docx"
            render_letter(letter, 2, path, demo=True)
            doc = Document(path)
            self.assertEqual(len(doc.tables), 18)
            cells = [c.text for c in doc.tables[1].rows[1].cells]
            self.assertTrue(cells[1].startswith("00"))
            self.assertEqual(cells[5], "")
            self.assertEqual(doc.tables[3].cell(1, 1).text, "")
            self.assertTrue(any(t.tag == qn("w:tr2bl") for t in doc.element.body.iter()))
            self.assertNotIn("{{", doc.element.body.xml)


if __name__ == "__main__":
    unittest.main()
