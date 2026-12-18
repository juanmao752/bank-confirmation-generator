"""Synthetic command-line handoff checks; never reads a real project workbook."""
from pathlib import Path
import json
import subprocess
import sys
import tempfile
import unittest
import zipfile
from docx import Document

ROOT = Path(__file__).resolve().parents[1]
CLI = ROOT / "scripts" / "run_pipeline.py"
FIXTURES = ROOT / "tests" / "fixtures"
SPLIT = FIXTURES / "分表结构.xlsx"
ANSWERS = FIXTURES / "虚构确认记录.json"


class ReleaseSmoke(unittest.TestCase):
    def _call(self, action, base, *flags):
        return subprocess.run(
            [sys.executable, "-B", str(CLI), action, "--format", "1",
             "--excel", str(SPLIT), *map(str, flags)], cwd=base, text=True,
            capture_output=True, timeout=30,
        )

    def test_pending_and_no_overwrite(self):
        with tempfile.TemporaryDirectory(prefix="合成函证测试") as tmp:
            p = Path(tmp)
            report = p / "report.json"
            call = self._call("preflight", p, "--report", report)
            self.assertEqual(call.returncode, 2, call.stdout + call.stderr)
            data = json.loads(report.read_text(encoding="utf-8"))
            self.assertGreater(len(data["letters"]), 0)
            self.assertTrue(all(x["status"] != "可生成" for x in data["letters"]))
            original = report.read_bytes()
            again = self._call("preflight", p, "--report", report)
            self.assertNotEqual(again.returncode, 0)
            self.assertEqual(report.read_bytes(), original)

    def test_one_command_with_structural_and_timings(self):
        with tempfile.TemporaryDirectory(prefix="合成函证生成") as tmp:
            p = Path(tmp)
            out = p / "out"
            times = p / "timings.json"
            args = ("--answers", ANSWERS, "--out-dir", out, "--demo",
                    "--layout", "structural", "--timings", times)
            call = self._call("generate", p, *args)
            self.assertEqual(call.returncode, 0, call.stdout + call.stderr)
            docs = sorted(out.glob("*.docx"))
            self.assertEqual(len(docs), 2)
            self.assertEqual(len(list(out.glob("*.xlsx"))), 1)
            for f in docs:
                d = Document(f)
                self.assertTrue(d.tables)
                with zipfile.ZipFile(f) as z:
                    self.assertIsNone(z.testzip())
                    self.assertFalse(any(x.startswith("xl/") or "vbaProject" in x
                                         for x in z.namelist()))
            log = times.read_text(encoding="utf-8")
            self.assertIsInstance(json.loads(log), dict)
            self.assertNotIn(str(SPLIT), log)
            original = {f.name: f.read_bytes() for f in out.iterdir() if f.is_file()}
            again = self._call("generate", p, *args)
            self.assertNotEqual(again.returncode, 0)
            self.assertEqual(original, {f.name: f.read_bytes() for f in out.iterdir() if f.is_file()})
