"""Regression tests for v0.1.1 fixes covering P1, P2, and P3 items."""

from copy import deepcopy
import json
from pathlib import Path
import subprocess
import sys
from tempfile import TemporaryDirectory
import unittest
from zipfile import ZipFile, ZIP_DEFLATED

from docx import Document
from openpyxl import Workbook, load_workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))
sys.path.insert(0, str(ROOT / "tests"))

import control_table as ct
from excel_input import Cell, visible_sheets
import import_jimu_xlsm as jimu
from preflight import clean_value, preflight
import run_pipeline
from schema import ITEMS
from test_preflight_integrity import MemoryBook
from word_output import render_letter

FIXTURES = ROOT / "tests" / "fixtures"
SPLIT = FIXTURES / "分表结构.xlsx"
SUPP_TEMPLATE = ROOT / "templates" / "函证基本信息补充表.xlsx"
CTRL_TEMPLATE = next((ROOT / "templates").glob("3-8-2*.xlsx"))
ANSWERS = json.loads((FIXTURES / "虚构确认记录.json").read_text(encoding="utf-8"))
PYTHON = sys.executable


class V011RegressionsTest(unittest.TestCase):
    def setUp(self):
        tmp = TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name)

    def test_p1_1_float_tail_and_over15_digits_blocked_in_preflight(self):
        # 0.1 + 0.2 -> 0.30000000000000004 (17 significant digits) must fail in preflight,
        # not pass preflight and later crash in control_table._number().
        for bad in (0.1 + 0.2, 1234567890123456):
            with self.assertRaises(ValueError):
                clean_value("amount", Cell(bad, "test.xlsx::存款!F3"))
        self.assertEqual(clean_value("amount", Cell("1,234.567890", "test.xlsx::存款!F3")), "1,234.567890")

        book = MemoryBook(list(visible_sheets(SPLIT)))
        deposit = book.sheet("1.银行存款")
        deposit[2][3] = Cell(0.1 + 0.2, deposit[2][3].source)
        report = preflight([book], 1, answers=deepcopy(ANSWERS))
        self.assertEqual(report["letters"][0]["status"], "待补或确认")
        self.assertTrue(any("15" in i["message"] or "精度" in i["message"]
                            for i in report["letters"][0]["issues"]))

    def test_p1_2_account_list_strips_whitespace_and_keeps_leading_zeros(self):
        xlsx_list = self.root / "开户清单.xlsx"
        wb = Workbook()
        ws = wb.active
        ws.append(["银行账号"])
        ws.append([" 0000 1234\n0000000001 "])
        ws.append(["000012340000000002"])
        wb.save(xlsx_list)
        wb.close()
        self.assertEqual(
            ct.read_account_list(xlsx_list),
            ["000012340000000001", "000012340000000002"],
        )

        txt_list = self.root / "开户清单.txt"
        txt_list.write_text(" 0000 1234 0000000001 \n000012340000000002\n", encoding="utf-8")
        self.assertEqual(
            ct.read_account_list(txt_list),
            ["000012340000000001", "000012340000000002"],
        )

        report = preflight([SPLIT], 1, answers=deepcopy(ANSWERS))
        accounts = ct.accounts_from_report(report)
        out = self.root / "control.xlsx"
        info = ct.fill(CTRL_TEMPLATE, out, accounts, account_list=[" 0000 1234\n0000000001 ", "000012340000000002"])
        self.assertEqual(info["orphans"], [])

    def test_p1_3_entrusted_loan_and_discount_date_order(self):
        book = MemoryBook(list(visible_sheets(SPLIT)))
        book.add(
            "4.委托贷款",
            ("serial", "account_name", "account", "counterparty", "currency", "rate",
             "amount", "term_start", "term_end", "remark"),
            ("IDX-01", "虚构示例科技有限公司", "0001", "甲委托方", "CNY", "3.5%", 1000,
             "2025-12-31", "2025-01-01", "无"),
        )
        answers = deepcopy(ANSWERS)
        answers["letters"] = {"DEMO-001": {"scope": ["4"], "negative": []}}
        report = preflight([book], 1, answers=answers)
        self.assertIn("起始日晚于到期或终止日", str(report["letters"][0]["issues"]))

        book2 = MemoryBook(list(visible_sheets(SPLIT)))
        book2.add(
            "4.委托贷款",
            ("serial", "account_name", "account", "counterparty", "currency", "rate",
             "amount", "term", "remark"),
            ("IDX-01", "虚构示例科技有限公司", "0001", "甲委托方", "CNY", "3.5%", 1000,
             "2025/12/31至2025/1/1", "无"),
        )
        report2 = preflight([book2], 1, answers=answers)
        self.assertIn("起始日晚于到期或终止日", str(report2["letters"][0]["issues"]))

        book3 = MemoryBook(list(visible_sheets(SPLIT)))
        book3.add(
            "4.委托贷款",
            ("serial", "account_name", "account", "counterparty", "currency", "rate",
             "amount", "term", "remark"),
            ("IDX-01", "虚构示例科技有限公司", "0001", "甲委托方", "CNY", "3.5%", 1000,
             "2025-02-30至2025-03-01", "无"),
        )
        report3 = preflight([book3], 1, answers=answers)
        self.assertIn("起止日期无效", str(report3["letters"][0]["issues"]))

        book4 = MemoryBook(list(visible_sheets(SPLIT)))
        book4.add(
            "8.票据贴现",
            ("serial", "draft", "acceptor", "currency", "amount", "draft_date",
             "maturity", "discount_date", "discount_rate", "discount_amount"),
            ("IDX-01", "DRAFT-1", "承兑行", "CNY", 1000, "2025-05-01",
             "2025-04-01", "2025-06-01", "2.5%", 990),
        )
        answers8 = deepcopy(ANSWERS)
        answers8["letters"] = {"DEMO-001": {"scope": ["8"], "negative": []}}
        report4 = preflight([book4], 1, answers=answers8)
        self.assertIn("起始日晚于到期或终止日", str(report4["letters"][0]["issues"]))

    def test_p2_4_no_zip_strict_kwarg_and_length_mismatch_raises(self):
        for folder in (ROOT / "scripts", ROOT / "tests"):
            for pyfile in folder.glob("*.py"):
                if pyfile.name == "test_v011_regressions.py":
                    continue
                self.assertNotIn("strict=True", pyfile.read_text(encoding="utf-8"), str(pyfile))
        with self.assertRaises(ValueError):
            list(run_pipeline._zip_strict([1, 2], [1]))

    def test_p2_5_corrupt_xls_reports_clean_value_error(self):
        bad_xls = self.root / "corrupt.xls"
        bad_xls.write_bytes(b"not-a-valid-xls-file")
        with self.assertRaises(ValueError):
            list(visible_sheets(bad_xls))
        proc = subprocess.run(
            [PYTHON, "-B", str(ROOT / "scripts" / "run_pipeline.py"),
             "preflight", "--format", "1", "--excel", str(bad_xls)],
            capture_output=True, text=True, encoding="utf-8", timeout=30,
        )
        self.assertEqual(proc.returncode, 1)
        self.assertIn("执行失败：", proc.stderr)
        self.assertNotIn("Traceback", proc.stderr)

    def test_p2_6_xlsm_relative_paths_allowed_and_traversal_blocked(self):
        def build_xlsm(path, target):
            sheets = '<sheet name="基本信息" sheetId="1" r:id="r1"/>'
            rels = f'<Relationship Id="r1" Type="{jimu.REL}/worksheet" Target="{target}"/>'
            header = '<row r="1"><c t="inlineStr" r="B1"><is><t>被审计单位名称</t></is></c><c t="inlineStr" r="C1"><is><t>被函证单位名称</t></is></c><c t="inlineStr" r="D1"><is><t>索引号</t></is></c><c t="inlineStr" r="G1"><is><t>授权支付的银行账户</t></is></c></row>'
            with ZipFile(path, "x", ZIP_DEFLATED) as z:
                z.writestr("xl/workbook.xml", f'<workbook xmlns="{jimu.SML}" xmlns:r="{jimu.REL}"><sheets>{sheets}</sheets></workbook>')
                z.writestr("xl/_rels/workbook.xml.rels", f'<Relationships xmlns="{jimu.PKG_REL}">{rels}</Relationships>')
                z.writestr("xl/styles.xml", f'<styleSheet xmlns="{jimu.SML}"><cellXfs><xf/></cellXfs></styleSheet>')
                z.writestr("xl/worksheets/s1.xml", f'<worksheet xmlns="{jimu.SML}"><sheetData>{header}</sheetData></worksheet>')
                z.writestr("outside.xml", f'<worksheet xmlns="{jimu.SML}"><sheetData>{header}</sheetData></worksheet>')

        ok_xlsm = self.root / "rel.xlsm"
        build_xlsm(ok_xlsm, "./worksheets/s1.xml")
        book = jimu.read_jimu(ok_xlsm)
        self.assertEqual(book.sheets[0][0], "基本信息")

        for bad_target in ("../outside.xml", "../xl/worksheets/s1.xml"):
            bad_xlsm = self.root / f"{abs(hash(bad_target))}.xlsm"
            build_xlsm(bad_xlsm, bad_target)
            with self.assertRaises(ValueError):
                jimu.read_jimu(bad_xlsm)

    def test_p2_7_control_cli_rejects_duplicate_json_and_nan_and_supports_xlsm(self):
        dup_json = self.root / "dup.json"
        dup_json.write_text('{"letters": {"a": {}, "a": {}}}', encoding="utf-8")
        out_xlsx = self.root / "ctrl.xlsx"
        proc = subprocess.run(
            [PYTHON, "-B", str(ROOT / "scripts" / "control_table.py"),
             "--excel", str(SPLIT), "--answers", str(dup_json), "--out", str(out_xlsx)],
            capture_output=True, text=True, encoding="utf-8", timeout=30,
        )
        self.assertNotEqual(proc.returncode, 0)
        self.assertIn("重复键", proc.stderr)

        nan_json = self.root / "nan.json"
        nan_json.write_text('{"letters": {"a": NaN}}', encoding="utf-8")
        proc2 = subprocess.run(
            [PYTHON, "-B", str(ROOT / "scripts" / "control_table.py"),
             "--excel", str(SPLIT), "--answers", str(nan_json), "--out", str(out_xlsx)],
            capture_output=True, text=True, encoding="utf-8", timeout=30,
        )
        self.assertNotEqual(proc2.returncode, 0)
        self.assertIn("非有限", proc2.stderr)

        from test_jimu_pipeline import _fake_zip
        xlsm_path = self.root / "jimu.xlsm"
        _fake_zip(xlsm_path, duplicate=False)
        xlsm_answers = self.root / "xlsm_answers.json"
        xlsm_answers.write_text(json.dumps({
            **ANSWERS,
            "letters": {"jimu.xlsm / 索引 IDX-01": {"number": "DEMO-XLSM-1", "base_date": "2030-06-30", "scope": ["1"]}},
        }, ensure_ascii=False), encoding="utf-8")
        proc3 = subprocess.run(
            [PYTHON, "-B", str(ROOT / "scripts" / "control_table.py"),
             "--excel", str(xlsm_path), "--answers", str(xlsm_answers), "--out", str(out_xlsx)],
            capture_output=True, text=True, encoding="utf-8", timeout=30,
        )
        self.assertEqual(proc3.returncode, 0, proc3.stderr)
        self.assertTrue(out_xlsx.exists())

    def test_p3_8_control_template_desensitized(self):
        wb = load_workbook(CTRL_TEMPLATE)
        ws = wb.active
        self.assertEqual(ws["C5"].value, "底稿索引号")
        for row in ws.iter_rows(values_only=True):
            for val in row:
                self.assertNotIn("国投", str(val or ""))
        wb.close()

    def test_p3_9_supplement_template_has_engagement_standard(self):
        wb = load_workbook(SUPP_TEMPLATE)
        ws = wb.active
        labels = [ws.cell(r, 1).value for r in range(7, ws.max_row + 1)]
        self.assertIn("函证依据", labels)
        row_idx = labels.index("函证依据") + 7
        self.assertEqual(ws.cell(row_idx, 2).number_format, "@")
        wb.close()

        filled = self.root / "filled_broker_supp.xlsx"
        wb = load_workbook(SUPP_TEMPLATE)
        ws = wb.active
        values = {**ANSWERS["project"], "firm": "示例证券股份有限公司", "purpose": "保荐尽职调查",
                  "engagement_standard": "监管规则适用指引——发行类第5号"}
        for r in range(7, ws.max_row + 1):
            label = ws.cell(r, 1).value
            for field, val in values.items():
                from schema import META_LABELS
                if label == META_LABELS.get(field):
                    ws.cell(r, 2).value = val
        wb.save(filled)
        wb.close()
        answers = deepcopy(ANSWERS)
        answers["project"] = {}
        report = preflight([SPLIT], 1, supplement_path=filled, answers=answers)
        self.assertTrue(all(l["status"] == "可生成" for l in report["letters"]), report)

    def test_p3_10_debit_account_waiver_only_via_confirmed_answers(self):
        book = MemoryBook(list(visible_sheets(SPLIT)))
        ledger = book.sheet("发函科目清单")
        # Clear debit_account in source sheet for DEMO-001
        ledger[2][6] = Cell(None, ledger[2][6].source)
        # Missing debit_account still blocks
        report_missing = preflight([book], 1, answers=deepcopy(ANSWERS))
        self.assertEqual(report_missing["letters"][0]["status"], "待补或确认")

        # Source cell saying "不适用" without confirmed answer still blocks
        book_src = MemoryBook(list(visible_sheets(SPLIT)))
        book_src.sheet("发函科目清单")[2][6] = Cell("不适用", book_src.sheet("发函科目清单")[2][6].source)
        report_src = preflight([book_src], 1, answers=deepcopy(ANSWERS))
        self.assertEqual(report_src["letters"][0]["status"], "待补或确认")

        # Confirmed waiver passes preflight and removes debit paragraph in Word
        answers = deepcopy(ANSWERS)
        answers["letters"] = {"DEMO-001": {"debit_account": "不适用"}}
        report_ok = preflight([book], 1, answers=answers)
        letter = report_ok["letters"][0]
        self.assertEqual(letter["status"], "可生成", letter["issues"])
        self.assertNotIn("debit_account", letter["meta"])
        out_docx = self.root / "waived.docx"
        render_letter(letter, 1, out_docx, demo=True)
        text = "\n".join(p.text for p in Document(out_docx).paragraphs)
        self.assertNotIn("支取办理本询证函回函服务的费用", text)

        # Source has real debit_account while project sets waiver -> conflict blocks
        answers_conflict = deepcopy(ANSWERS)
        answers_conflict["project"]["debit_account"] = "无需扣款"
        report_conflict = preflight([SPLIT], 1, answers=answers_conflict)
        self.assertEqual(report_conflict["letters"][0]["status"], "待补或确认")

    def test_p3_11_annex_sequence_header_mapped_and_sequence_only_row_ignored(self):
        book = MemoryBook(list(visible_sheets(SPLIT)))
        book.add(
            "资金池",
            ("serial", "序号", *ITEMS["annex"][1][1:]),
            ("IDX-01", 1, "甲", "0001", "乙", "0002", "CNY", -10, "无"),
            ("", 2, None, None, None, None, None, None, None),
        )
        answers = deepcopy(ANSWERS)
        answers["letters"] = {"DEMO-001": {"scope": ["1", "annex"], "negative": []}}
        report = preflight([book], 1, answers=answers)
        annex_table = next(t for t in report["tables"] if "资金池" in t["name"])
        self.assertEqual(annex_table["unmapped_headers"], [])
        self.assertEqual(report["letters"][0]["status"], "可生成", report["letters"][0]["issues"])


if __name__ == "__main__":
    unittest.main()
