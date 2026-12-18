"""同机复测：只对虚构样例生成复核稿；可选本地 XLSM 仅预检，不打印内容。

  python tests/benchmark_pipeline.py --runs 5
  python tests/benchmark_pipeline.py --baseline /可信的原1215目录 --sample /私有项目/积木式.xlsm

--baseline 会执行指定目录的旧版 Python 代码，只能选择已核验可信的源码。
不测 Word 自动化；在 Windows 上不要运行会自动唤起 Word 的旧版对照。
"""
import argparse
import json
import os
from pathlib import Path
from statistics import median
import subprocess
import sys
from tempfile import TemporaryDirectory
from time import perf_counter

ROOT = Path(__file__).resolve().parents[1]
FIXTURES = ROOT / "tests" / "fixtures"
SPLIT = FIXTURES / "分表结构.xlsx"
ANSWERS = FIXTURES / "虚构确认记录.json"


def evaluate(root, old, sample, generate=False):
    # The supplied old version uses mkdtemp without cleanup. Contain both that
    # directory and its raw preflight report in a disposable private directory.
    if sample and generate:
        raise ValueError("只允许对内置虚构样例生成复核稿。")
    with TemporaryDirectory(prefix="bank-benchmark-") as base:
        out = Path(base)
        report = out / "report.json"
        args = [sys.executable, "-B", str(root / "scripts" / "run_pipeline.py"),
                "generate" if generate else "preflight", "--format", "1",
                "--excel", str(sample or SPLIT), "--report", str(report)]
        if not sample:
            args.extend(["--answers", str(ANSWERS)])
        if generate:
            args.extend(["--demo", "--out-dir", str(out / "output")])
        if not old:
            args.extend(["--timings", str(out / "timings.json")])
            if generate:
                args.extend(["--layout", "structural"])
        env = {**os.environ, "TMPDIR": base, "TEMP": base, "TMP": base}
        t = perf_counter()
        process = subprocess.run(args, capture_output=True,
                                 env=env, cwd=base, timeout=120)
        elapsed = perf_counter() - t
        if process.returncode not in ((0, 2) if sample else (0,)) or not report.exists():
            raise RuntimeError(f"入口运行失败：退出码 {process.returncode}，请在受控项目目录排查。")
        data = json.loads(report.read_text(encoding="utf-8"))
        counts = {"exit": process.returncode, "letters": len(data["letters"]),
                  "ready": sum(l["status"] == "可生成" for l in data["letters"]),
                  "detail_rows": sum(t["row_count"] for t in data["tables"] if t["kind"] == "detail")}
        if generate:
            if len(list((out / "output").glob("*.docx"))) != 2 or len(list((out / "output").glob("*.xlsx"))) != 1:
                raise RuntimeError("虚构样例未输出两份复核稿和一份控制表。")
        stages = {} if old else json.loads((out / "timings.json").read_text(encoding="utf-8"))["stages_s"]
        return counts, {"wall": elapsed, **stages}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--runs", type=int, default=5)
    parser.add_argument("--sample", type=Path, help="指定的本地积木式 XLSM；绝不调用 generate")
    parser.add_argument("--baseline", type=Path, help="可信的原 1215 目录；会执行其中代码")
    args = parser.parse_args()
    if args.runs < 1 or args.runs > 50:
        parser.error("--runs 必须为 1～50")
    if args.sample and (not args.sample.is_file() or args.sample.suffix.lower() != ".xlsm"):
        parser.error("仅接受存在的积木式 .xlsm 样本")
    versions = [("current", ROOT)]
    if args.baseline:
        if sys.platform == "win32":
            parser.error("旧版可能启动 Word，请在非 Windows 环境做离线对照。")
        versions.insert(0, ("baseline", args.baseline.resolve()))
    cases = [("fixture_preflight", None, False), ("fixture_generate", None, True)]
    if args.sample:
        cases.insert(0, ("xlsm_preflight", args.sample.resolve(), False))
    result = {}
    for case, sample, generate in cases:
        rows = {name: [] for name, _ in versions}
        for run in range(args.runs):
            for name, root in (versions if run % 2 == 0 else versions[::-1]):
                rows[name].append(evaluate(root, name == "baseline", sample, generate))
        result[case] = {}
        for name, measurements in rows.items():
            counts, stages = measurements[0]
            if any(c != counts for c, _ in measurements):
                raise RuntimeError("同版多次运行的结构计数不一致。")
            result[case][name] = {**counts,
                "wall_s": [round(s["wall"], 4) for _, s in measurements],
                "medians_s": {key: round(median(s[key] for _, s in measurements), 4) for key in stages}}
    print(json.dumps(result, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
