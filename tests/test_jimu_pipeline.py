"""Parser and CLI protections using artificial OOXML fragments, never a real audit workbook."""
import hashlib
import json
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
from unittest.mock import patch
from zipfile import ZipFile, ZIP_DEFLATED

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))
import import_jimu_xlsm as jimu
from preflight import preflight
import run_pipeline


def _inline(ref, value):
    return f'<c t="inlineStr" r="{ref}"><is><t>{value}</t></is></c>'


def _row(n, columns):
    return f'<row r="{n}">' + "".join(_inline(f"{col}{n}", text) for col, text in columns.items()) + '</row>'


def _fake_zip(path, *, external=False, detail_header="银行账号", duplicate=True):
    # Deliberately not an Excel document: only the minimum parser inputs and inert sentinels.
    names = ("基本信息", "存款", "15")
    sheets = "".join(f'<sheet name="{name}" sheetId="{i}" r:id="r{i}"/>' for i, name in enumerate(names, 1))
    attrs = ' TargetMode="External"' if external else ""
    rels = "".join(f'<Relationship Id="r{i}" Type="{jimu.REL}/worksheet" Target="worksheets/s{i}.xml"'
                   + (attrs if i == 2 else "") + "/>" for i in (1, 2, 3))
    dispatch = _row(1, {"B": "被审计单位名称", "C": "被函证单位名称", "D": "索引号", "G": "授权支付的银行账户"})
    dispatch += _row(3, {"B": "虚构公司", "C": "虚构银行", "D": "IDX-01", "G": "0000123"})
    heads = dict(zip("ABCEFGHIJKLM", ("索引号", "账户名称", detail_header, "币种", "利率", "账户类型",
                                      "账户余额", "是否属于资金归集（资金池或其他资金管理）账户",
                                      "起始日期", "终止日期", "是否存在冻结、担保或其他使用限制", "备注")))
    fields = {"A": "IDX-01", "B": "虚构账户", "C": "0000\n123", "E": "CNY", "G": "活期",
              "H": "0", "I": "否", "J": "不适用", "K": "不适用", "L": "否", "M": "无"}
    data = _row(2, heads)
    for n in ([4, 5] if duplicate else [4]):
        data += _row(n, fields).replace("</row>", f'<c s="1" r="F{n}"><v>0.015</v></c></row>')
    # The XML dimension is intentionally too small. The previous importer truncated valid data here.
    data += '<row r="6">' + ''.join(f'<c r="AA{i}" s="0"/>' for i in range(6000)) + '</row>'
    page = _row(4, {"I": "IDX-01"}) + _row(5, {"A": "聘请的旧项目机构正在对本公司某期间的财务报表进行审计，按照旧条文的要求"})
    with ZipFile(path, "x", ZIP_DEFLATED) as z:
        z.writestr("xl/workbook.xml", f'<workbook xmlns="{jimu.SML}" xmlns:r="{jimu.REL}"><sheets>{sheets}</sheets></workbook>')
        z.writestr("xl/_rels/workbook.xml.rels", f'<Relationships xmlns="{jimu.PKG_REL}">{rels}</Relationships>')
        z.writestr("xl/styles.xml", f'<styleSheet xmlns="{jimu.SML}"><cellXfs><xf/><xf numFmtId="10"/></cellXfs></styleSheet>')
        for i, payload in enumerate((dispatch, data, page), 1):
            z.writestr(f"xl/worksheets/s{i}.xml", f'<worksheet xmlns="{jimu.SML}"><dimension ref="A1:B2"/>'
                       f'<sheetData>{payload}</sheetData></worksheet>')
        z.writestr("xl/vbaProject.bin", b"not a macro")
        z.writestr("xl/externalLinks/externalLink1.xml", b"never read")


class JimuSafety(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.base = Path(temp.name)
        self.source = self.base / "fixture.xlsm"

    def test_read_only_preserves_duplicates_coordinates_and_requires_confirmation(self):
        _fake_zip(self.source)
        digest = hashlib.sha256(self.source.read_bytes()).digest()
        opening = ZipFile.open

        def guarded(archive, name, mode="r", *args, **kwargs):
            self.assertEqual(mode, "r")
            self.assertTrue(name.startswith("xl/worksheets/") or name in {
                "xl/workbook.xml", "xl/_rels/workbook.xml.rels", "xl/styles.xml", "xl/sharedStrings.xml"})
            return opening(archive, name, mode, *args, **kwargs)

        with patch.object(ZipFile, "open", guarded):
            book = jimu.read_jimu(self.source)
            report = preflight([book], 1)
        self.assertEqual(hashlib.sha256(self.source.read_bytes()).digest(), digest)
        self.assertEqual(list(self.base.iterdir()), [self.source])
        first = report["letters"][0]
        self.assertEqual(first["status"], "待补或确认")
        self.assertNotIn("number", first["meta"])
        self.assertNotIn("firm", first["meta"])
        self.assertEqual(report["xlsm_candidates"][0]["dispatch"], "fixture.xlsm::基本信息!D3")
        self.assertEqual(report["xlsm_candidates"][0]["fields"]["firm"], "fixture.xlsm::15!A5")
        self.assertNotIn("旧项目机构", json.dumps(report, ensure_ascii=False))
        self.assertTrue(all(item["status"] == "unconfirmed" for item in first["items"].values()))
        deposits = first["items"]["1"]
        self.assertEqual(deposits["source_row_count"], 2)
        self.assertEqual(deposits["sources"][0][1], "fixture.xlsm::存款!C4")
        self.assertEqual(deposits["rows"][0][1], "0000123")
        self.assertEqual(deposits["rows"][0][3], "1.5%")
        answers = json.loads((ROOT / "tests" / "fixtures" / "虚构确认记录.json").read_text(encoding="utf-8"))
        answers["letters"] = {first["id"]: {"number": "DEMO-1", "base_date": "2030-06-30", "scope": ["1"]}}
        answers["rows"] = {"fixture.xlsm::存款!5": {"disposition": "exclude"}}
        reviewed = preflight([book], 1, answers=answers)
        self.assertFalse(reviewed["issues"])
        self.assertEqual(reviewed["letters"][0]["status"], "可生成", reviewed["letters"][0]["issues"])
        self.assertEqual(reviewed["letters"][0]["items"]["1"]["source_row_count"], 1)

    def test_invalid_relationship_and_shifted_column_stop(self):
        for i, options in enumerate([{"external": True}, {"detail_header": "错误列"}]):
            p = self.base / f"{i}.xlsm"
            _fake_zip(p, **options)
            with self.assertRaises(ValueError):
                jimu.read_jimu(p)

    def test_uncached_formula_and_error_are_not_missing_values(self):
        for body in ("<f>1+1</f>", '<v>#REF!</v>'):
            markup = f'<c xmlns="{jimu.SML}" r="A1" t="e">{body}</c>'
            cell = jimu._value(jimu.ET.fromstring(markup), "sheet!A1", [], [], False)
            self.assertTrue(cell.error)

    def test_cli_blocks_unconfirmed_without_exposing_values_in_metrics(self):
        _fake_zip(self.source)
        times = self.base / "timings.json"
        output = self.base / "out"
        process = subprocess.run([sys.executable, "-B", str(ROOT / "scripts" / "run_pipeline.py"),
                                "generate", "--format", "1", "--excel", str(self.source), "--out-dir",
                                str(output), "--timings", str(times)], capture_output=True, text=True, timeout=30)
        self.assertEqual(process.returncode, 2, process.stderr)
        self.assertFalse(output.exists())
        text = times.read_text(encoding="utf-8")
        for sensitive in ("fixture", "IDX-01", "0000123", "虚构", "旧项目", str(self.base)):
            self.assertNotIn(sensitive, text + process.stdout + process.stderr)
        self.assertEqual(json.loads(text)["generated"], 0)

    def test_publishing_does_not_overwrite_or_leave_previous_members_after_collision(self):
        source = self.base / "source"
        source.write_text("new", encoding="utf-8")
        other = self.base / "previous.docx"
        other.write_text("existing", encoding="utf-8")
        first = self.base / "fresh.docx"
        counts = {"generated": 0}
        with self.assertRaises(FileExistsError):
            run_pipeline._publish([(source, first), (source, other)], counts)
        self.assertEqual(other.read_text(encoding="utf-8"), "existing")
        self.assertFalse(first.exists())
        self.assertEqual(counts["generated"], 0)
        self.assertEqual(counts["cleanup_unverified"], 0)

    def test_answers_cannot_silently_override_duplicate_json_keys(self):
        with self.assertRaises(ValueError):
            json.loads('{"letters":{"a":{"number":"A","number":"B"}}}', object_pairs_hook=run_pipeline._unique_keys)


if __name__ == "__main__":
    unittest.main()
