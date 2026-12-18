"""Synthetic forms only. No source XLSM, bank data, native Office or network required."""
import json
import os
from pathlib import Path
import subprocess
import sys
from tempfile import TemporaryDirectory
from types import SimpleNamespace
import unittest
from unittest.mock import patch

from docx import Document
from docx.oxml.ns import qn
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))

from check_layout_word import cell_state, _check_one
import control_table as ct
import formatting
from formatting import TABLE_MAX_TWIPS
from make_control_template import build
from preflight import preflight
import signature_layout as layout
from word_output import render_letter

FIXTURES = ROOT / "tests" / "fixtures"
INPUT = FIXTURES / "分表结构.xlsx"
ANSWERS = json.loads((FIXTURES / "虚构确认记录.json").read_text(encoding="utf-8"))
TEMPLATE = next((ROOT / "templates").glob("3-8-2*.xlsx"))


class Files(unittest.TestCase):
    def setUp(self):
        tmp = TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name)

    def report(self, fmt):
        report = preflight([INPUT], fmt, answers=ANSWERS)
        self.assertFalse(report["issues"])
        self.assertTrue(all(x["status"] == "可生成" for x in report["letters"]))
        return report

    def generate(self, fmt, change=None):
        entry = self.report(fmt)["letters"][0]
        if change:
            change(entry)
        return render_letter(entry, fmt, self.root / f"{fmt}.docx", demo=True)


class Layout(Files):
    def test_form_roles_widths_page_breaks_and_exclusions(self):
        for fmt in (1, 2):
            path = self.generate(fmt)
            doc = Document(path)
            sig = layout.inspect_structure(path)["signature"]
            self.assertEqual(sig, 17 if fmt == 1 else 1)
            self.assertIn("预留签章", doc.tables[sig - 1]._tbl.xml)
            self.assertIn("银行盖章", doc.tables[-1]._tbl.xml)
            self.assertNotIn("{{", doc.element.body.xml)
            self.assertNotIn("中国证监会等法规", doc.element.body.xml)
            self.assertIn("中国注册会计师审计准则", doc.element.body.xml)
            self.assertNotIn("w:tblpPr", doc.element.body.xml)
            for table in doc.tables:
                self.assertLessEqual(sum(c.width.twips for c in table.columns), TABLE_MAX_TWIPS)
            for ti in (14 + fmt - 1, 15 + fmt - 1):
                row = doc.tables[ti].rows[-1]
                self.assertTrue(all("w:tr2bl" in c._tc.xml and not c.text.strip() for c in row.cells))
            deposit = doc.tables[fmt - 1]
            self.assertEqual(deposit.cell(1, 1).paragraphs[0].runs[0].font.size.pt, 10.5)
            self.assertEqual(deposit.cell(1, 1).paragraphs[0].paragraph_format.line_spacing, 1.5)
            self.assertEqual(deposit.cell(1, 5).text, "0.00" if fmt == 1 else "")
            bank = next(p for p in doc.paragraphs if "以下由被询证银行填列" in p.text)
            self.assertTrue(bank.paragraph_format.page_break_before)

    def test_negative_annex_and_format_two_bank_cells(self):
        for fmt in (1, 2):
            path = self.generate(fmt, lambda x: x["items"]["annex"].update(status="none", rows=[]))
            cells = Document(path).tables[15 + fmt - 1].rows[-1].cells
            self.assertEqual(cells[0].text, "")
            self.assertTrue(all(c.text == ("无" if fmt == 1 else "") for c in cells[1:]))
            self.assertTrue(all("w:tr2bl" not in c._tc.xml for c in cells))

    def test_format_mismatch_and_bare_fourteen_are_blocked(self):
        with self.assertRaises(ValueError):
            render_letter(self.report(1)["letters"][0], 2, self.root / "bad.docx")
        with self.assertRaises(ValueError):
            render_letter(self.report(2)["letters"][0], 1, self.root / "bad.docx")
        with self.assertRaises(ValueError):
            self.generate(1, lambda x: x["items"]["14"].update(status="none", rows=[]))

    def test_signature_repair_preserves_previous_authorization(self):
        path = self.generate(2, lambda x: x["meta"].update(acceptance_info="示例受理口径"))
        before = Document(path)
        text = [p.text for p in before.paragraphs if p.text]
        self.assertTrue(layout.insert_signature_page_break(path))
        self.assertFalse(layout.insert_signature_page_break(path))
        self.assertEqual([p.text for p in Document(path).paragraphs if p.text], text)
        self.assertIn("示例受理口径", Document(path).element.body.xml)

    def test_no_false_native_pass(self):
        path = self.generate(1)
        with patch.object(layout.sys, "platform", "linux"):
            for mode in ("structural", "auto", "word"):
                result = layout.check_batch([path], mode)
                self.assertEqual((result["status"], result["word_checked"]), ("pending", 0))
        with patch.object(layout.sys, "platform", "win32"), patch.object(layout, "_word_batch") as worker:
            worker.side_effect = subprocess.TimeoutExpired("isolated-worker", 1)
            self.assertEqual(layout.check_batch([path], timeout=1)["status"], "pending")
            worker.side_effect = None
            worker.return_value = {"complete": True, "errors": [], "word_checked": 1,
                                   "fixed": 0, "cells_checked": 0}
            self.assertEqual(layout.check_batch([path])["status"], "pending")
        self.assertEqual(layout.check_batch([])["status"], "failed")
        doc = Document(path)
        doc.tables[16].rows[0].cells[0].text = "缺失"
        doc.save(path)
        self.assertEqual(layout.check_batch([path], "structural")["status"], "failed")

    def test_sheet_keys_in_remarks_never_disguise_table_roles(self):
        def change(letter):
            letter["items"]["1"]["rows"][0][-1] = "复核人及预留签章仅为示例文本"
            letter["items"]["14"].update(status="included", rows=[["第一项目：无"], ["第二项目：无"]])
        path = self.generate(1, change)
        self.assertEqual(layout.inspect_structure(path)["signature"], 17)
        doc = Document(path)
        self.assertIn("w:tblLayout", doc.tables[0]._tbl.xml)
        for row in doc.tables[14].rows:
            self.assertEqual(row.height.twips, 397)

    def test_infeasible_account_width_never_silently_relaxes(self):
        def change(entry):
            entry["items"]["1"]["rows"][0][1] = "9" * 165
        with self.assertRaisesRegex(ValueError, "可打印"):
            self.generate(1, change)

    def test_unknown_y_and_recheck(self):
        class Chars:
            Count = 2
            def __init__(self, split=False):
                self.split = split
            def __call__(self, index):
                page = index if self.split else 1
                return SimpleNamespace(Text="x", Information=lambda k: page if k == 3 else -1)
        self.assertIsNone(cell_state(SimpleNamespace(Range=SimpleNamespace(Characters=Chars()))))
        class Tables:
            Count = 18
            def __init__(self, split):
                self.rng = SimpleNamespace(Characters=Chars(split), Text="预留签章")
            def __call__(self, i):
                return SimpleNamespace(Range=self.rng)
        docs = [SimpleNamespace(Tables=Tables(split), Repaginate=lambda: None, Close=lambda save: None)
                for split in (True, False)]
        word = SimpleNamespace(Documents=SimpleNamespace(Open=lambda *a, **k: docs.pop(0)))
        result = {"word_checked": 0, "fixed": 0, "cells_checked": 0, "errors": []}
        job = {"path": self.generate(1), "signature": 17, "targets": []}
        _check_one(word, job, 1, True, result)
        self.assertFalse(docs)
        self.assertEqual((result["word_checked"], result["fixed"]), (1, 1))

    def test_font_paths_uses_env_without_hardcoded_drive(self):
        formatting._font_data.cache_clear()
        try:
            with patch.dict(os.environ, {}, clear=True):
                self.assertIsNone(formatting._font_paths())
                self.assertIsNone(formatting._font_data())
            formatting._font_data.cache_clear()
            with patch.dict(os.environ, {"WINDIR": str(self.root)}, clear=True):
                self.assertEqual(
                    formatting._font_paths(),
                    (
                        os.path.join(str(self.root), "Fonts", "simfang.ttf"),
                        os.path.join(str(self.root), "Fonts", "times.ttf"),
                    ),
                )
        finally:
            formatting._font_data.cache_clear()


class Control(Files):
    def test_control_rows_match_source_for_both_formats(self):
        source = load_workbook(INPUT, data_only=True)
        expected = [(r[0], r[8], r[4], r[3], r[5])
                    for r in source["1.银行存款"].iter_rows(min_row=3, values_only=True)]
        source.close()
        for fmt in (1, 2):
            report = self.report(fmt)
            accounts = ct.accounts_from_report(report)
            target = self.root / f"{fmt}.xlsx"
            info = ct.fill(TEMPLATE, target, accounts)
            self.assertEqual((info["rows"], info["total_row"]), (3, 11))
            self.assertTrue(info["mixed_currency"])
            self.assertIsNone(info["amount_sum"])
            book = load_workbook(target)
            sheet = book.active
            self.assertEqual(len(sheet.merged_cells.ranges), 35)
            self.assertEqual(sheet.freeze_panes, "E8")
            actual = [(r[3], r[6], r[8], r[11], r[12])
                      for r in sheet.iter_rows(min_row=8, max_row=10, values_only=True)]
            self.assertEqual(actual, expected)
            self.assertEqual([sheet[f"K{i}"].value for i in (8, 9, 10)], [1, None, 1])
            self.assertIsNone(sheet["L11"].value)
            self.assertIn("SUM(M8:M10)", sheet["M11"].value)
            self.assertIn("COUNT(L8,N8)=2", sheet["P8"].value)
            book.close()
            report["letters"][1]["status"] = "待补或确认"
            self.assertEqual(len(ct.accounts_from_report(report)), 2)

    def test_blanks_zero_orphans_and_literal_fields(self):
        rows = ct.accounts_from_report(self.report(1))
        rows[0].update(company="=1+1", bank="", cny_amount=None)
        rows[1].update(cny_amount=None)
        rows[2].update(currency="", cny_amount=None, amount=None)
        target = self.root / "table.xlsx"
        info = ct.fill(TEMPLATE, target, rows, account_list=[rows[0]["account"], "0000000999"])
        self.assertEqual(len(info["unconverted"]), 1)
        self.assertTrue(info["missing_bank"])
        self.assertEqual(len(info["missing_amount"]), 1)
        wb = load_workbook(target)
        sheet = wb.active
        self.assertEqual(sheet["E8"].data_type, "s")
        self.assertIsNone(sheet["F8"].value)
        self.assertEqual(sheet["M8"].value, 0)
        self.assertIsNone(sheet["M9"].value)
        self.assertIsNone(sheet["M10"].value)
        self.assertEqual(sheet["AH11"].value, "0000000999")
        self.assertEqual(sheet["K12"].value, "=SUM(K8:K10)")
        self.assertNotIn("M11", sheet["M12"].value)
        wb.close()
        with self.assertRaises(FileExistsError):
            ct.fill(TEMPLATE, target, [])

    def test_no_reverse_sums_and_200_rows(self):
        row = ct.accounts_from_report(self.report(1))[0]
        for count in (0, 1, 200):
            data = [dict(row, account=f"{i:018d}") for i in range(count)]
            target = self.root / f"n{count}.xlsx"
            info = ct.fill(TEMPLATE, target, data)
            wb = load_workbook(target)
            self.assertEqual(wb.active.max_row, 7 if not count else 8 + count)
            if count:
                self.assertEqual(wb.active[f"K{8 + count}"].value, f"=SUM(K8:K{7 + count})")
            else:
                self.assertIsNone(info["total_row"])
            wb.close()

    def test_export_template_and_reject_unreliable_numbers(self):
        rows = ct.accounts_from_report(self.report(1))
        src = self.root / "control.xlsx"
        ct.fill(TEMPLATE, src, rows)
        out = self.root / "blank.xlsx"
        build(src, out, out.with_suffix(".styles.json"))
        wb = load_workbook(out)
        self.assertEqual(wb.active.max_row, 7)
        self.assertEqual(wb.active.freeze_panes, "E8")
        wb.close()
        for bad in ("12,3", "NaN", "Infinity", "1234567890123456"):
            with self.assertRaises(ValueError):
                ct._number(bad)

    def test_mixed_dates_and_account_list(self):
        rows = ct.accounts_from_report(self.report(1))
        rows[0]["base_date"] = "2029年6月30日"
        target = self.root / "table.xlsx"
        with self.assertRaises(ValueError):
            ct.fill(TEMPLATE, target, rows, year_label="2030")
        info = ct.fill(TEMPLATE, target, rows)
        self.assertTrue(info["mixed_dates"])
        wb = load_workbook(target)
        self.assertNotEqual(wb.active["B8"].value, wb.active["B9"].value)
        self.assertIsNone(wb.active["M11"].value)
        wb.close()
        listing = self.root / "list.txt"
        listing.write_text("000012345678\n000012345678\n", encoding="utf-8")
        self.assertEqual(ct.read_account_list(listing), ["000012345678"])
        listing.write_text("电话：01012345678", encoding="utf-8")
        with self.assertRaises(ValueError):
            ct.read_account_list(listing)
