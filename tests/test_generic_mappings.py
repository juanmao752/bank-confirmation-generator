"""Institution-independent header recognition with synthetic in-memory rows."""

from copy import deepcopy
import unittest

from test_preflight_integrity import ANSWERS, SPLIT, MemoryBook
from excel_input import visible_sheets
from preflight import preflight


class GenericMappings(unittest.TestCase):
    def setUp(self):
        self.fixture = MemoryBook(list(visible_sheets(SPLIT)))
        self.answers = deepcopy(ANSWERS)

    def add_variant(self, sheet, *rows, name=None):
        if name is None:
            name = sheet
        self.fixture.sheets = [(s, r) for s, r in self.fixture.sheets if s != sheet]
        self.fixture.add(name, *rows)

    def report(self, fmt=1):
        return preflight([self.fixture], fmt, answers=self.answers)

    def test_renamed_reordered_headers_beyond_row_sixty(self):
        original = self.fixture.sheet("1.银行存款")
        reordered = (6, 8, 7, 11, 3, 4, 9, 10, 12, 13, 14, 15, 5, 0, 1)
        rows = [tuple(row[i].value for i in reordered) for row in original[2:]]
        headers = (None, "银行账户号码", "银行户名", "是否资金归集", "金额（原币）", "货币种类", "利率",
                   "账户类型", "起始日期", "终止日期", "是否受限", "备注", "折合人民币余额", "询证函编号", "函证索引号")
        self.add_variant("1.银行存款", *([("标题",)] * 70), headers, *rows, name="往来表X")
        report = self.report()
        self.assertEqual(report["issues"], [])
        self.assertTrue(all(l["status"] == "可生成" for l in report["letters"]))
        table = next(t for t in report["tables"] if t["item"] == "1")
        self.assertEqual(table["header_row"], 71)
        self.assertEqual(table["columns"]["B"], "account")
        evidence = report["letters"][0]["items"]["1"]["sources"][0]
        self.assertTrue(evidence[1].endswith("往来表X!B72"))

    def _grouped(self, groups, bottom):
        original = self.fixture.sheet("1.银行存款")
        rows = [tuple(cell.value for cell in row) for row in original[2:]]
        headers = tuple(cell.value for cell in original[0])
        # Match grouped columns D/F to original amounts; other labels retain order.
        parent = [None] * len(headers)
        leaf = list(headers)
        for col, case in zip((3, 5), zip(groups, bottom)):
            parent[col], leaf[col] = case
        self.add_variant("1.银行存款", tuple(parent), tuple(leaf), *rows, name="余额明细X")

    def test_two_row_titles_in_both_orders_and_functional_currency_stays_separate(self):
        self._grouped(("账面余额", "本位币"), ("原币", "金额"))
        report = self.report()
        self.assertFalse(report["issues"])
        table = next(t for t in report["tables"] if t["item"] == "1")
        self.assertEqual((table["columns"]["D"], table["columns"]["F"]), ("amount", "local_amount"))
        row = report["letters"][0]["control_rows"][1]
        self.assertEqual(row["amount"], "1,475.27")
        self.assertEqual(row["cny_amount"], "")
        self.assertTrue(row["sources"]["unconverted_local_amount"].endswith("!F4"))
        pick = next(t for t in report["mapping_review"] if t["item"] == "1")
        self.assertEqual(pick["selected"]["columns"]["F"]["parent"]["label"], "本位币")
        self.assertEqual(pick["selected"]["columns"]["D"]["field"], "amount")
        self.answers["mappings"] = {f"{SPLIT.name}::余额明细X": {"row": 2, "columns": {"F": "cny_amount"}}}
        self.assertEqual(self.report()["letters"][0]["control_rows"][1]["cny_amount"], "10,641.79")

    def test_currency_group_leaf_conflict_blocks_until_confirmed(self):
        self._grouped(("人民币", "折人民币金额"), ("原币余额", "折人民币金额"))
        report = self.report()
        self.assertIn("不同货币口径", str(report["issues"]))
        self.assertTrue(all(l["status"] != "可生成" for l in report["letters"]))
        self.answers["mappings"] = {f"{SPLIT.name}::余额明细X": {"row": 2, "columns": {"D": "amount"}}}
        self.assertTrue(all(l["status"] == "可生成" for l in self.report()["letters"]))

    def test_unlabeled_amount_is_not_inferred_from_adjacent_currency_or_local_amount(self):
        self._grouped(("账面", "本位币"), ("余额", "金额"))
        r = self.report()
        self.assertIn("未标明金额口径", str(r["letters"][0]["issues"]))
        self.assertIn("不将本位币", str(r["letters"][0]["issues"]))
        self.assertEqual(r["letters"][0]["items"]["1"]["rows"][1][5], "")
        self.assertEqual(r["letters"][0]["control_rows"][1]["cny_amount"], "")

    def test_duplicate_same_amount_heading_does_not_silently_choose_first(self):
        original = self.fixture.sheet("1.银行存款")
        rows = [tuple(cell.value for cell in row) for row in original[2:]]
        headings = [cell.value for cell in original[0]]
        headings[3] = "原币金额"
        headings[5] = "原币金额"
        self.add_variant("1.银行存款", headings, *rows)
        report = self.report()
        self.assertIn("多列候选", str(report["issues"]))
        review = next(t for t in report["mapping_review"] if t["item"] == "1")
        self.assertEqual(review["selected"]["columns"]["D"]["field"], "amount")
        self.assertEqual(review["selected"]["columns"]["F"]["field"], "amount")
        self.answers["mappings"] = {f"{SPLIT.name}::1.银行存款": {"row": 1, "columns": {"F": None}}}
        self.assertTrue(all(l["status"] == "可生成" for l in self.report()["letters"]))

    def test_incompatible_second_table_requires_explicit_review(self):
        original = self.fixture.sheet("1.银行存款")
        rows = [tuple(cell.value for cell in row) for row in original[2:]]
        full = [cell.value for cell in original[0]]
        moved = list(reversed(full))
        self.add_variant("1.银行存款", full, *rows, (), moved, *[tuple(reversed(r)) for r in rows])
        report = self.report()
        self.assertIn("多个不相容", str(report["issues"]))
        self.answers["mappings"] = {f"{SPLIT.name}::1.银行存款": {"row": 1, "end_row": 4}}
        self.assertTrue(all(l["status"] == "可生成" for l in self.report()["letters"]))

    def test_template_required_markers_are_exact_and_reported(self):
        original = self.fixture.sheet("1.银行存款")
        full = tuple(cell.value for cell in original[0])
        data = [tuple(cell.value for cell in row) for row in original[2:]]
        marker = ("索引号(必填)", "编号（必填）") + (None,) * (len(full) - 2)
        self.add_variant("1.银行存款", full, marker, *data)
        report = self.report()
        self.assertFalse(report["issues"])
        mapping = next(t for t in report["mapping_review"] if t["item"] == "1")
        self.assertTrue(mapping["non_data_rows"][0]["source"].endswith("!2"))
        lookalike = ("编号-本期", "索引号001") + data[0][2:]
        self.add_variant("1.银行存款", full, lookalike, *data)
        report = self.report()
        self.assertIn("无法唯一匹配", str(report["issues"]))

    def test_explicit_kind_and_unknown_column_mapping(self):
        name = "受理清单X"
        self.add_variant("发函科目清单",
                         ("外部业务号", "内部钩稽号", "对象抬头", "申请人", "用于扣费的账号", "状态日"),
                         ("DEMO-001", "IDX-01", "甲支行", "某主体", "0001", "2030-06-30"),
                         ("DEMO-002", "IDX-02", "乙支行", "某主体", "0002", "2030-06-30"),
                         name=name)
        self.answers["mappings"] = {f"{SPLIT.name}::{name}": {"row": 1, "kind": "dispatch",
            "columns": dict(zip("ABCDEF", ("number", "serial", "bank", "company", "debit_account", "base_date")))}}
        self.answers["letters"] = {n: {"scope": ["1"]} for n in ("DEMO-001", "DEMO-002")}
        report = self.report()
        self.assertEqual(report["issues"], [])
        self.assertTrue(all(l["status"] == "可生成" for l in report["letters"]))


if __name__ == "__main__":
    unittest.main()
