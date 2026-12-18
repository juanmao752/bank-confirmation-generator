"""Public synthetic fixtures only: source/evidence checks for both form variants."""

from copy import deepcopy
from dataclasses import replace
import json
from pathlib import Path
import sys
import unittest

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))

from excel_input import Cell, _match, get_column_letter, visible_sheets
from preflight import clean_value, preflight, parse_scope
from schema import ITEMS

FIXTURES = ROOT / "tests" / "fixtures"
SPLIT = FIXTURES / "分表结构.xlsx"
ANSWERS = json.loads((FIXTURES / "虚构确认记录.json").read_text(encoding="utf-8"))


class MemoryBook:
    """Same read-only adapter contract as the XLSM importer; no Excel writes."""

    def __init__(self, sheets, name=SPLIT.name):
        self.name = name
        self.sheets = deepcopy(sheets)

    def sheet(self, name):
        return dict(self.sheets)[name]

    def add(self, name, *rows):
        self.sheets.append((name, [[Cell(value, f"{self.name}::{name}!{get_column_letter(ci)}{ri}")
                                  for ci, value in enumerate(row, 1)] for ri, row in enumerate(rows, 1)]))


class PreflightIntegrityTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.original = list(visible_sheets(SPLIT))

    def setUp(self):
        self.book = MemoryBook(self.original)
        self.ledger = self.book.sheet("发函科目清单")
        self.deposit = self.book.sheet("1.银行存款")
        self.answers = deepcopy(ANSWERS)

    def report(self, form=1):
        return preflight([self.book], form, answers=self.answers)

    def first(self, form=1):
        return self.report(form)["letters"][0]

    def scope(self, codes, negative=()):
        self.answers["letters"] = {"DEMO-001": {"scope": codes, "negative": list(negative)}}

    def test_mapped_blanks_fill_eligible_fields_only_and_trace_stays_aligned(self):
        for index in (3, 11, 12, 14, 15):
            self.deposit[2][index] = replace(self.deposit[2][index], value=None)
        first = self.first()
        self.assertEqual(first["status"], "待补或确认")
        item = first["items"]["1"]
        self.assertEqual(len(item["sources"][0]), len(item["rows"][0]))
        self.assertEqual(len(item["sources"][0]), len(ITEMS["1"][1]))
        for field, expected in {"amount": "0.00", "pool": "否", "open_date": "",
                                "restriction": "否", "remark": "无"}.items():
            self.assertEqual(item["rows"][0][ITEMS["1"][1].index(field)], expected)
        self.assertEqual(first["control_rows"][0]["amount"], "0.00")
        self.assertEqual(len(first["blank_defaults"]), 4)
        self.answers["rows"] = {f"{SPLIT.name}::1.银行存款!3": {
            "amount": 0, "pool": "否", "open_date": "不适用", "restriction": "否", "remark": "无"}}
        ready = self.first()
        self.assertEqual(ready["status"], "可生成", ready["issues"])
        self.assertEqual(ready["blank_defaults"], [])
        self.assertEqual(ready["control_rows"][0]["amount"], "0.00")
        self.assertIn("用户确认@", ready["control_rows"][0]["sources"]["amount"])
        self.assertTrue(ready["items"]["1"]["sources"][0][5].endswith("!D3"))

    def test_control_rows_respect_disposition_scope_and_overrides_in_both_forms(self):
        self.answers["rows"] = {
            f"{SPLIT.name}::1.银行存款!3": {"disposition": "exclude"},
            f"{SPLIT.name}::1.银行存款!4": {"amount": "1,234.5678", "cny_amount": None, "account": "001\n234"},
        }
        for form in (1, 2):
            first = self.first(form)
            self.assertEqual(first["status"], "可生成", first["issues"])
            deposits = [r for r in first["control_rows"] if r["item"] == "1"]
            self.assertEqual(len(deposits), 1)
            self.assertEqual(deposits[0]["account"], "001234")
            self.assertEqual(deposits[0]["amount"], "1,234.5678")
            self.assertEqual(deposits[0]["cny_amount"], "")
            self.assertEqual(first["items"]["1"]["rows"][0][5], "1,234.5678" if form == 1 else "")
        self.scope(["2"])
        self.assertEqual(self.first()["control_rows"], [])

    def test_same_account_foreign_currency_and_zero_balance_are_preserved(self):
        letter = self.first(2)
        controls = [r for r in letter["control_rows"] if r["item"] == "1"]
        self.assertEqual([r["currency"] for r in controls], ["CNY", "USD"])
        self.assertEqual(controls[0]["amount"], "0.00")
        self.assertEqual(len(letter["items"]["1"]["rows"]), 1)
        self.assertEqual(sum(bool(v) for v in letter["items"]["1"]["rows"][0]), 1)

    def test_recipient_and_fee_bank_are_not_opening_branches(self):
        self.assertEqual(self.first()["control_rows"][0]["opening_bank"], "")
        self.assertEqual(_match(Cell("开户银行", "X"), None), "opening_bank")
        self.assertEqual(_match(Cell("函证收件银行", "X"), None), "bank")
        self.answers["letters"] = {"DEMO-001": {"opening_bank": "本函已确认的开户网点"}}
        self.answers["rows"] = {f"{SPLIT.name}::1.银行存款!3": {"opening_bank": "本行特定网点"}}
        first = self.first()
        self.assertEqual(first["status"], "可生成", first["issues"])
        self.assertEqual(first["control_rows"][0]["opening_bank"], "本行特定网点")
        self.assertEqual(first["control_rows"][1]["opening_bank"], "本函已确认的开户网点")
        self.assertNotEqual(first["meta"]["bank"], first["control_rows"][0]["opening_bank"])

    def test_format_two_duplicate_ledger_rows_cannot_inflate_control_totals(self):
        self.deposit.append(deepcopy(self.deposit[2]))
        letter = self.first(2)
        self.assertEqual(letter["status"], "待补或确认")
        self.assertIn("重复行", str(letter["issues"]))

    def test_old_pages_are_hints_not_answers(self):
        self.answers = {}
        self.book.candidates = [{"dispatch": "样例.xlsm::基本信息!D2", "fields": {"firm": "样例.xlsm::1!A4"}}]
        report = self.report()
        self.assertEqual(report["xlsm_candidates"], self.book.candidates)
        self.assertNotIn("firm", report["letters"][0]["meta"])
        self.assertEqual(report["letters"][0]["status"], "待补或确认")

    def test_unrecognized_business_sheet_blocks_release(self):
        self.book.add("担保（包含保函）提供", ("未识别的模板",), ("未知",))
        report = self.report()
        self.assertTrue(report["issues"])
        self.assertTrue(all(l["status"] == "待补或确认" for l in report["letters"]))

    def test_positive_negative_and_exclusion_are_distinct(self):
        self.scope(["1", "annex"])
        self.assertEqual(self.first()["status"], "待补或确认")
        self.scope(["1", "annex"], ["annex"])
        first = self.first()
        self.assertEqual(first["status"], "可生成", first["issues"])
        self.assertEqual(first["items"]["annex"]["status"], "none")
        self.assertEqual(first["items"]["14"]["status"], "excluded")
        self.scope(["1"], ["1"])
        self.assertIn("同时有业务行", str(self.first()["issues"]))
        self.scope(["1"], ["2"])
        self.assertIn("必须列入", str(self.first()["issues"]))

    def test_other_requires_specific_subject_even_for_negative(self):
        self.scope(["14"], ["14"])
        self.assertIn("第14项", str(self.first()["issues"]))
        self.scope(["14"])
        self.book.add("其他", ("serial", "remark"), ("IDX-01", "无"))
        self.assertIn("第14项", str(self.first()["issues"]))
        self.answers["rows"] = {f"{SPLIT.name}::其他!2": {"remark": "已签约但尚未放款的贷款：无"}}
        self.assertEqual(self.first()["status"], "可生成")
        self.assertEqual(self.first(2)["status"], "待补或确认")
        self.answers["letters"]["DEMO-001"]["acceptance_info"] = "第14项请查询已签约但尚未放款的贷款。"
        letter = self.first(2)
        self.assertEqual(letter["status"], "可生成")
        self.assertEqual(letter["items"]["14"]["rows"], [])

    def test_duplicate_dispatch_is_not_coalesced(self):
        self.ledger.append(deepcopy(self.ledger[2]))
        report = self.report()
        self.assertEqual(len(report["letters"]), 3)
        self.assertEqual([l["status"] for l in report["letters"]], ["待补或确认", "可生成", "待补或确认"])
        self.scope(["1"])
        self.assertIn("匹配多份函", str(self.report()["issues"]))

    def test_detail_sheet_item_conflict_blocks_only_affected_letter(self):
        self.answers["rows"] = {f"{SPLIT.name}::1.银行存款!3": {"item": "2"}}
        a, b = self.report()["letters"]
        self.assertIn("页签项目不一致", str(a["issues"]))
        self.assertEqual(b["status"], "可生成")

    def test_unmatched_or_conflicting_confirmation_prevents_any_release(self):
        for option, value in (
                ("rows", {"未提供.xlsx::任意!1": {"amount": "0"}}),
                ("mappings", {"未提供.xlsx::任意": {"row": 2}}),
                ("letters", {"DEMO-001": {}, f"{SPLIT.name} / 索引 IDX-01": {}})):
            with self.subTest(section=option):
                report = preflight([self.book], 1, answers={**self.answers, option: value})
                self.assertTrue(report["issues"])
                self.assertTrue(all(l["status"] == "待补或确认" for l in report["letters"]))
        with self.assertRaises(ValueError):
            preflight([self.book], 1, answers=self.report())

    def test_do_not_borrow_an_unmatched_key_from_a_sibling_workbook(self):
        sibling = MemoryBook(self.original, "另一份.xlsx")
        for row in dict(sibling.sheets)["发函科目清单"][2:]:
            for i in (0, 1):
                row[i] = replace(row[i], value="OTHER-" + row[i].value)
        report = preflight([self.book, sibling], 1, answers=self.answers)
        self.assertIn("无法唯一匹配", str(report["issues"]))
        self.assertEqual(report["letters"][0]["items"]["1"]["source_row_count"], 2)
        self.assertTrue(all(l["status"] != "可生成" for l in report["letters"]))

    def test_formula_scope_is_not_a_confirmation_and_errors_never_become_zero(self):
        self.ledger[2][13] = replace(self.ledger[2][13], formula=True)
        self.deposit[2][3] = replace(self.deposit[2][3], value=None, error="公式没有保存可读取的结果")
        first = self.first()
        self.assertIn("公式推算", str(first["issues"]))
        self.assertIn("没有保存", str(first["issues"]))
        self.assertEqual(first["items"]["1"]["rows"][0][5], "")

    def test_explicit_date_and_period_checks(self):
        self.assertEqual(clean_value("draft_date", Cell("2030/5/\n18", "X")), "2030/5/18")
        self.assertEqual(clean_value("base_date", Cell("2030/5/18", "X")), "2030年5月18日")
        self.answers["rows"] = {f"{SPLIT.name}::3.注销的银行存款账户!3": {"close_date": "2030/7/1"}}
        self.assertIn("不在本函销户查询期间", str(self.first()["issues"]))
        self.answers["rows"] = {f"{SPLIT.name}::1.银行存款!3": {"account_type": "定期存款"}}
        self.assertIn("定期存款", str(self.first()["issues"]))

    def test_annex_sequence_is_not_a_distinct_business_key(self):
        self.scope(["annex"])
        data = ("IDX-01", "甲", "0001", "乙", "0002", "CNY", -10, "无")
        self.book.add("资金池", ("serial", *ITEMS["annex"][1][1:]), data, data)
        self.assertIn("重复行", str(self.first()["issues"]))

    def test_scope_numeric_and_alias_disambiguation(self):
        self.assertEqual(parse_scope(Cell(1.0, "X"), []), ["1"])
        for bad in ("1-3", "1.2", "1/2", "1， 无"):
            issues = []
            parse_scope(Cell(bad, "X"), issues)
            self.assertTrue(issues, bad)
        for value, item, expected in (("end_date", "1", "end_date"), ("endDate", "4", "term_end"),
                                      ("rate", "11", "fx_rate"), ("rate", "1", "rate")):
            self.assertEqual(_match(Cell(value, "X"), item), expected)

    def test_identifiers_numbers_and_rates(self):
        self.assertEqual(clean_value("account", Cell(123, "X", "000000")), "000123")
        self.assertEqual(clean_value("amount", Cell("1,234.567890", "X")), "1,234.567890")
        self.assertEqual(clean_value("rate", Cell(.0135, "X", "0.00%")), "1.35%")
        self.assertEqual(clean_value("rate", Cell(.001, "X", "0.0000")), "0.0010")
        for field, value in (("account", 1234567890123456), ("draft", "1.234E+19"), ("amount", "2,30"),
                             ("amount", "NaN"), ("rate", "1.35"), ("amount", "1e200"), ("open_date", "/")):
            with self.assertRaises(ValueError, msg=(field, value)):
                clean_value(field, Cell(value, "X"))

    def test_non_audit_and_broker_require_explicit_basis(self):
        for key, value in (("purpose", "非审计业务"), ("firm", "示例证券公司")):
            self.answers["project"] = {**ANSWERS["project"], key: value}
            self.assertIn("确认函证依据", str(self.first()["issues"]))
            self.answers["project"]["engagement_standard"] = "本项目已明确的适用规则"
            self.assertEqual(self.first()["status"], "可生成")


if __name__ == "__main__":
    unittest.main()
