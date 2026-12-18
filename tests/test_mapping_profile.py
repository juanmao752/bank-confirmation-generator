"""Only artificial template inputs. No project workbook or approved project contents."""
import json
from pathlib import Path
import subprocess
import sys
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch
from zipfile import ZipFile, ZIP_DEFLATED

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))
from excel_input import Cell, visible_sheets
from import_jimu_xlsm import _write_xlsx
from mapping_profile import apply_profile, save_profile


def _fixture(path, *, parent="原币", swapped=False, title="模板页", note="函证基准日",
             data="本期账户内容", extra_row=False, gap=0):
    headers = ["函证索引", "起始日期", "endingDate", "余额", "币种"]
    if swapped:
        headers[3], headers[4] = headers[4], headers[3]
    values = [[""] * len(headers) for _ in range(gap)] + [
        ["分组表头", "", "", parent, ""],
        headers,
        ["", "", note, "", ""],
        ["IDX-999", "2030-06-01", "2030-06-30", 120, data],
    ]
    if extra_row:
        values.append(["IDX-998", "2030-06-01", "2030-06-30", 0, "第二行不同业务"])
    p = path.with_suffix(".parts.xlsx")
    _write_xlsx(p, [(title, [[(v, "General") for v in row] for row in values])])
    # Add a valid exact parent merge for the fixtures that share the same layout.
    with ZipFile(p) as children, ZipFile(path, "x", ZIP_DEFLATED) as archive:
        for member in children.namelist():
            content = children.read(member)
            if member == "xl/worksheets/sheet1.xml":
                content = content.replace(b"</worksheet>", (f'<mergeCells count="1"><mergeCell ref="D{gap + 1}:E{gap + 1}"/>'
                                                                         '</mergeCells></worksheet>').encode())
            archive.writestr(member, content)


class MappingProfileTest(unittest.TestCase):
    def setUp(self):
        work = TemporaryDirectory()
        self.addCleanup(work.cleanup)
        self.folder = Path(work.name)
        self.source = self.folder / "不同机构确认源.xlsx"
        self.target = self.folder / "本期.xlsx"
        self.mapping = {"row": 2, "item": "1", "columns": {"D": "amount"}}
        self.answers = {"mappings": {f"{self.source.name}::模板页": self.mapping},
                        "letters": {"禁止复用的函号": {"negative": ["2"], "number": "生成编号"}},
                        "project": {"firm": "不得留存的项目名称"},
                        "rows": {"禁止复用的行": {"account": "000090022"}}}
        _fixture(self.source, data="原账户禁止带出")

    def test_exact_profile_reuses_structure_without_any_project_answers(self):
        _fixture(self.target, data="本期另一账号", extra_row=True)
        profile = save_profile(self.source, self.answers)
        limited = apply_profile(self.target, profile)
        self.assertEqual(limited, {"mappings": {"本期.xlsx::模板页": self.mapping}})
        self.assertEqual(set(profile), {"version", "entries"})
        contents = json.dumps([profile, limited], ensure_ascii=False)
        for forbidden in (self.source.name, "禁止", "不得留存", "生成编号", "000090022", "本期另一账号", "原账户"):
            self.assertNotIn(forbidden, contents)

    def test_renamed_sheet_swapped_column_changed_parent_changed_note_all_block(self):
        profile = save_profile(self.source, self.answers)
        for i, changed in enumerate(({"title": "其他机构页"}, {"swapped": True}, {"parent": "本位币"},
                                     {"note": "销户查询截止日"})):
            with self.subTest(changed=changed):
                dest = self.folder / f"变版{i}.xlsx"
                _fixture(dest, **changed)
                with self.assertRaisesRegex(ValueError, "不完全一致"):
                    apply_profile(dest, profile)

    def test_unmerged_parent_and_duplicate_matches_are_not_approved(self):
        profile = save_profile(self.source, self.answers)
        sheet, rows = next(iter(visible_sheets(self.source)))
        self.assertEqual(rows[0][3].source, rows[0][4].source)
        rows[0][4] = Cell(rows[0][4].value, "本期.xlsx::模板页!E1", rows[0][4].number_format)
        with patch("mapping_profile.visible_sheets", return_value=iter([(sheet, rows)])):
            with self.assertRaisesRegex(ValueError, "不完全一致"):
                apply_profile(self.target, profile)
        _fixture(self.target)
        sheet, rows = next(iter(visible_sheets(self.target)))
        with patch("mapping_profile.visible_sheets", return_value=iter([(sheet, rows), (sheet, rows)])):
            with self.assertRaisesRegex(ValueError, "唯一匹配"):
                apply_profile(self.target, profile)

    def test_unapproved_or_project_specific_fields_are_rejected(self):
        for columns in ({"D": "scope"}, {"D": "negative"}, {"D": "unknown"}):
            answers = {"mappings": {f"{self.source.name}::模板页": {"row": 2, "columns": columns}}}
            with self.assertRaises(ValueError):
                save_profile(self.source, answers)
        with self.assertRaises(ValueError):
            save_profile(self.source, {"mappings": {f"{self.source.name}::模板页": {"columns": {"D": "amount"}}}})

    def test_explicit_header_after_row_60(self):
        late = self.folder / "靠后表头.xlsx"
        _fixture(late, gap=70)
        _fixture(self.target, gap=70, extra_row=True)
        rule = {**self.mapping, "row": 72}
        profile = save_profile(late, {"mappings": {f"{late.name}::模板页": rule}})
        self.assertEqual(apply_profile(self.target, profile), {"mappings": {"本期.xlsx::模板页": rule}})

    def test_cli_save_apply_and_use_in_preflight(self):
        _fixture(self.target, extra_row=True)
        conf = self.folder / "确认记录.json"
        profile = self.folder / "规则.json"
        answers = self.folder / "本期映射.json"
        report = self.folder / "本期预检.json"
        conf.write_text(json.dumps(self.answers, ensure_ascii=False), encoding="utf-8")
        program = [sys.executable, "-B", str(ROOT / "scripts" / "mapping_profile.py")]
        for parameters, expected in (
                (["save", "--excel", self.source, "--confirmed-answers", conf, "--out", profile], 0),
                (["apply", "--excel", self.target, "--profile", profile, "--out", answers], 0)):
            result = subprocess.run([*program, *map(str, parameters)], text=True, capture_output=True, timeout=30)
            self.assertEqual(result.returncode, expected, result.stderr)
        self.assertEqual(set(json.loads(answers.read_text(encoding="utf-8"))), {"mappings"})
        result = subprocess.run(
            [sys.executable, "-B", str(ROOT / "scripts" / "run_pipeline.py"), "preflight", "--format", "1",
             "--excel", str(self.target), "--answers", str(answers), "--report", str(report)],
            text=True, capture_output=True, timeout=30)
        self.assertEqual(result.returncode, 2, result.stderr)
        reviewed = json.loads(report.read_text(encoding="utf-8"))
        self.assertEqual(reviewed["tables"][0]["columns"]["D"], "amount")
        self.assertTrue(all(letter["status"] != "可生成" for letter in reviewed["letters"]))

    def test_apply_cli_is_exclusive_and_leaves_nothing_after_mismatch(self):
        _fixture(self.target, parent="本位币")
        profile = self.folder / "规则.json"
        profile.write_text(json.dumps(save_profile(self.source, self.answers)), encoding="utf-8")
        destination = self.folder / "输出.json"
        command = [sys.executable, "-B", str(ROOT / "scripts" / "mapping_profile.py"), "apply", "--excel",
                   str(self.target), "--profile", str(profile), "--out", str(destination)]
        call = subprocess.run(command, capture_output=True, text=True, timeout=30)
        self.assertEqual(call.returncode, 1)
        self.assertFalse(destination.exists())
        destination.write_text("原记录", encoding="utf-8")
        call = subprocess.run(command, capture_output=True, text=True, timeout=30)
        self.assertEqual(call.returncode, 1)
        self.assertEqual(destination.read_text(encoding="utf-8"), "原记录")


if __name__ == "__main__":
    unittest.main()
