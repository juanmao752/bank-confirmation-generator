"""Scope-limited defaults: only format-one, recognized, genuinely blank data cells."""

from copy import deepcopy
from dataclasses import replace
import hashlib
import json
from pathlib import Path
import subprocess
import sys
from tempfile import TemporaryDirectory
import unittest

from docx import Document
from openpyxl import load_workbook

from test_preflight_integrity import ANSWERS, FIXTURES, MemoryBook, ROOT, SPLIT
from excel_input import visible_sheets
from preflight import preflight
from schema import ITEMS


class BlankPolicyTest(unittest.TestCase):
    def setUp(self):
        self.book = MemoryBook(list(visible_sheets(SPLIT)))
        self.answers = deepcopy(ANSWERS)
        self.deposit = self.book.sheet("1.银行存款")
        self.ledger = self.book.sheet("发函科目清单")

    def replace(self, idx, value, row=2, **kwargs):
        self.deposit[row][idx] = replace(self.deposit[row][idx], value=value, **kwargs)

    def first(self, fmt=1):
        return preflight([self.book], fmt, answers=self.answers)["letters"][0]

    def test_actual_zero_and_default_zero_have_distinct_evidence(self):
        # Source row 3 already records a genuine zero; row 4 has no original
        # or converted amount. Both display zero, but only row 4 is imputed.
        self.replace(3, None, row=3)
        self.replace(5, None, row=3)
        first = self.first()
        self.assertEqual(first["status"], "可生成")
        self.assertEqual(first["blank_defaults"], [
            {"item": "1", "field": "amount", "source": f"{SPLIT.name}::1.银行存款!D4", "value": "0.00"},
        ])
        self.assertEqual([row[5] for row in first["items"]["1"]["rows"]], ["0.00", "0.00"])
        self.assertFalse(first["items"]["1"]["sources"][0][5].endswith("（空白默认）"))
        self.assertTrue(first["items"]["1"]["sources"][1][5].endswith("（空白默认）"))
        self.assertEqual(first["control_rows"][1]["amount"], "0.00")
        self.assertEqual(first["control_rows"][1]["cny_amount"], "")
        self.assertTrue(first["control_rows"][1]["sources"]["amount"].endswith("（空白默认）"))

    def test_ambiguous_amount_other_units_and_missing_column_are_not_blank(self):
        self.replace(3, None, row=3)  # Same row still has a nonzero converted amount.
        self.assertIn("折人民币金额非零", str(self.first()["issues"]))
        self.assertEqual(self.first()["blank_defaults"], [])
        self.replace(5, None, row=3)
        self.deposit[0][3] = replace(self.deposit[0][3], value="待识别金额栏")
        taken = self.first()
        self.assertIn("待补字段", str(taken["issues"]))
        self.assertEqual(taken["blank_defaults"], [])

    def test_error_explicit_placeholder_formula_string_and_manual_clear_not_imputed(self):
        for changes in (
            {"value": "待补"},
            {"value": ""},
            {"value": " "},
            {"value": None, "error": "公式没有保存可读取的结果", "formula": True},
        ):
            with self.subTest(**changes):
                self.deposit[2][3] = replace(self.deposit[2][3], **changes)
                first = self.first()
                self.assertEqual(first["blank_defaults"], [])
                self.assertEqual(first["status"], "待补或确认")
        self.deposit[2][3] = replace(self.deposit[2][3], value=None, error="", formula=False)
        self.answers["rows"] = {f"{SPLIT.name}::1.银行存款!3": {"amount": None}}
        self.assertEqual(self.first()["blank_defaults"], [])

    def test_no_defaults_in_format_two_unconfirmed_invalid_or_excluded_scope(self):
        self.replace(3, None)
        self.assertEqual(self.first(2)["blank_defaults"], [])
        self.assertEqual(self.first(2)["items"]["1"]["rows"][0][5], "")
        self.ledger[2][12] = replace(self.ledger[2][12], value=None)
        self.ledger[2][13] = replace(self.ledger[2][13], value=None)
        self.assertEqual(self.first()["blank_defaults"], [])
        self.answers["letters"] = {"DEMO-001": {"scope": ["1", "待补"]}}
        self.assertEqual(self.first()["blank_defaults"], [])
        self.answers["letters"] = {"DEMO-001": {"scope": ["2"]}}
        self.assertEqual(self.first()["items"]["1"]["status"], "excluded")
        self.assertEqual(self.first()["blank_defaults"], [])
        self.answers["letters"] = {"DEMO-001": {"scope": ["1"]}}
        self.answers["mappings"] = {f"{SPLIT.name}::1.银行存款": {"columns": {"F": "amount"}}}
        self.assertEqual(self.first()["blank_defaults"], [])

    def test_whole_empty_sections_never_become_negative(self):
        self.answers["letters"] = {"DEMO-001": {"scope": ["1", "14", "annex"]}}
        self.book.add("其他", ("serial", "remark"), ("IDX-01", None))
        first = self.first()
        self.assertEqual(first["status"], "待补或确认")
        self.assertEqual(first["items"]["14"]["status"], "included")
        self.assertEqual(first["items"]["annex"]["status"], "included")
        self.assertFalse(first["blank_defaults"])
        self.assertIn("第14项须写明", str(first["issues"]))

    def test_manual_clear_of_canonical_field_beats_blank_alias(self):
        self.answers["letters"] = {"DEMO-001": {"scope": ["11"], "negative": []}}
        sheet = "外汇买卖合约"
        self.book.add(sheet, ("serial", "fx_type", "contract", "sell_currency", "buy_currency",
                              "buySellMoney", "fx_rate", "settlement"),
                      ("IDX-01", "远期", "BA-B1", "CNY", "USD", None, "6.25", "2030-06-30"))
        first = self.first()
        self.assertEqual(first["status"], "可生成")
        self.assertEqual(first["blank_defaults"][0]["field"], "amount")
        self.assertTrue(first["blank_defaults"][0]["source"].endswith("!F2"))
        self.answers["rows"] = {f"{SPLIT.name}::{sheet}!2": {"amount": None}}
        first = self.first()
        self.assertEqual(first["blank_defaults"], [])
        self.assertEqual(first["status"], "待补或确认")

    def test_cli_renders_blank_defaults_and_persists_trace_without_touching_input(self):
        with TemporaryDirectory() as tmp:
            base = Path(tmp)
            source = base / "synthetic.xlsx"
            workbook = load_workbook(SPLIT)
            sheet = workbook["1.银行存款"]
            for addr in ("D3", "J3", "L3", "O3", "P3"):
                sheet[addr].value = None
            workbook.save(source)
            workbook.close()
            digest = hashlib.sha256(source.read_bytes()).digest()
            outdir, report = base / "words", base / "review.json"
            result = subprocess.run([sys.executable, "-B", str(ROOT / "scripts" / "run_pipeline.py"),
                "generate", "--excel", str(source), "--answers", str(FIXTURES / "虚构确认记录.json"),
                "--format", "1", "--out-dir", str(outdir), "--report", str(report),
                "--layout", "structural", "--demo"], text=True, capture_output=True, timeout=30)
            self.assertEqual(result.returncode, 0, result.stdout + result.stderr)
            self.assertEqual(digest, hashlib.sha256(source.read_bytes()).digest())
            self.assertIn("5 格按规则", result.stderr)
            first = json.loads(report.read_text(encoding="utf-8"))["letters"][0]
            self.assertEqual({d["field"] for d in first["blank_defaults"]},
                             {"amount", "rate", "pool", "restriction", "remark"})
            self.assertEqual({d["source"].split("!")[-1] for d in first["blank_defaults"]},
                             {"D3", "J3", "L3", "O3", "P3"})
            cells = Document(outdir / "DEMO-001.docx").tables[0].rows[1].cells
            self.assertEqual({f: cells[ITEMS["1"][1].index(f)].text for f in
                              ("amount", "rate", "pool", "restriction", "remark")},
                             {"amount": "0.00", "rate": "0%", "pool": "否", "restriction": "否", "remark": "无"})
            self.assertEqual(len(list(outdir.glob("*.xlsx"))), 1)


if __name__ == "__main__":
    unittest.main()
