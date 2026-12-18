"""从原始 Excel 预检、生成本地复核稿。未确认的数据不得推定为事实。"""
from time import perf_counter

STARTED = perf_counter()
import argparse
from contextlib import contextmanager
import json
import os
from pathlib import Path
import shutil
import sys
import tempfile
import unicodedata
from xml.etree.ElementTree import ParseError
from zipfile import BadZipFile

from preflight import preflight


@contextmanager
def _stage(metrics, name):
    started = perf_counter()
    try:
        yield
    finally:
        metrics["stages_s"][name] = round(perf_counter() - started, 6)


def _prepare_inputs(paths, answers):
    """仅在本次调用中持有 XLSM 数据；不得生成或合并猜测的确认记录。"""
    prepared = []
    for path in paths:
        if path.suffix.lower() == ".xlsm":
            from import_jimu_xlsm import read_jimu
            prepared.append(read_jimu(path))
        else:
            prepared.append(path)
    return prepared, answers


def _unique_keys(pairs):
    result = {}
    for key, value in pairs:
        if key in result:
            raise ValueError("确认记录包含重复键，请合并后再试。")
        result[key] = value
    return result


def _invalid_constant(_):
    raise ValueError("确认记录中含有非有限数值。")


def _zip_strict(left, right):
    left_seq = list(left)
    right_seq = list(right)
    if len(left_seq) != len(right_seq):
        raise ValueError("序列长度不一致")
    return zip(left_seq, right_seq)


def _commands():
    commands = argparse.ArgumentParser(description="从原始 Excel 预检并生成可编辑的银行询证函复核稿。")
    subparsers = commands.add_subparsers(dest="action", required=True)
    for action in ("preflight", "generate"):
        parser = subparsers.add_parser(action, allow_abbrev=False,
                                       help="预检与分函" if action == "preflight" else "仅为预检通过的函生成复核稿")
        parser.add_argument("--excel", required=True, type=Path, action="append", help="原始 Excel，可重复指定")
        parser.add_argument("--format", required=True, type=int, choices=(1, 2), help="项目组选定的函证格式")
        parser.add_argument("--supplement", type=Path, help="已填写的《函证基本信息补充表》")
        parser.add_argument("--answers", type=Path, help="本次明确确认的字段与分函口径 JSON")
        parser.add_argument("--report", type=Path, help="含项目敏感信息的预检 JSON，仅存项目私有目录")
        parser.add_argument("--timings", type=Path, help="仅含阶段耗时、运行状态和数量的 JSON")
        if action == "generate":
            parser.add_argument("--out-dir", type=Path, required=True, help="本次复核稿目录")
            parser.add_argument("--demo", action="store_true", help="虚构验收样稿标记")
            control = parser.add_mutually_exclusive_group()
            control.add_argument("--control-table", type=Path, help="3-8-2 控制表路径；默认随函证输出")
            control.add_argument("--no-control-table", action="store_true", help="本次不生成 3-8-2 控制表")
            parser.add_argument("--year-label", help="指定控制表 B 列年份；默认按各函基准日")
            parser.add_argument("--account-list", type=Path, help="开户清单，用于填控制表 AG/AH 比对列")
            parser.add_argument("--layout", choices=("auto", "structural", "word"), default="auto",
                                help="版式检查：自动、仅结构或必须通过 Word 复核")
            parser.add_argument("--layout-timeout", type=int, default=120, help="整批 Word 检查超时秒数")
    return commands


def _control_path(options):
    if not options.no_control_table:
        return options.control_table or options.out_dir / "3-8-2 银行账户核查控制表.xlsx"


def _check_new(paths):
    names = set()
    for path in paths:
        if path is None:
            continue
        key = unicodedata.normalize("NFC", str(path.resolve())).casefold()
        if path.is_symlink() or path.exists() or key in names:
            raise FileExistsError("输出已存在或路径冲突，请另用新文件或目录。")
        names.add(key)


def _write_json(path, data):
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("x", encoding="utf-8") as stream:
        json.dump(data, stream, ensure_ascii=False, indent=2, allow_nan=False)
        stream.write("\n")


def _write_control_table(options, report, destination):
    import control_table
    template = Path(__file__).resolve().parents[1] / "templates" / "3-8-2 银行账户核查控制表（空白模板）.xlsx"
    accounts = control_table.accounts_from_report(report)
    listed = control_table.read_account_list(options.account_list) if options.account_list else None
    result = control_table.fill(template, destination, accounts, year_label=options.year_label, account_list=listed,
                                style_file=template.with_suffix(".styles.json"))
    summary = {"rows": result["rows"]}
    for key, note in (("orphans", "个开户清单账号未在本批复核稿中出现，请核对 AH 列"),
                      ("unconverted", "个外币账户缺折人民币金额，M 列留空待核"),
                      ("missing_bank", "个账户未提供开户银行，F 列留空待核，不以收件行代填"),
                      ("missing_amount", "个账户缺账面余额，待核"),
                      ("missing_currency", "个账户缺币种，待核")):
        summary[key] = len(result.get(key, []))
        if summary[key]:
            print(f"控制表：{summary[key]} {note}。", file=sys.stderr)
    for key, label in (("mixed_currency", "多种币种"), ("mixed_dates", "多个基准日")):
        summary[key] = bool(result.get(key))
        if summary[key]:
            print(f"控制表含{label}，请按组核对。", file=sys.stderr)
    return summary


def _publish(files, metrics):
    """Never replace another batch. On an I/O failure only undo our own exclusive creates."""
    created = []
    try:
        for source, destination in files:
            destination.parent.mkdir(parents=True, exist_ok=True)
            with source.open("rb") as src, destination.open("xb") as dest:
                created.append((destination, os.fstat(dest.fileno())))
                shutil.copyfileobj(src, dest)
        metrics["generated"] = sum(p.suffix == ".docx" for p, _ in created)
    except OSError:
        remaining = 0
        for path, original in reversed(created):
            try:
                if original.st_ino and os.path.samestat(path.lstat(), original):
                    path.unlink()
                else:
                    remaining += 1
            except FileNotFoundError:
                pass
            except OSError:
                remaining += 1
        metrics["publish_incomplete"] = True
        metrics["cleanup_unverified"] = remaining
        print(f"发布中断，禁止使用本批文件；尚有 {remaining} 个路径需手动核对。", file=sys.stderr)
        raise


def _generate(options, report, ready, metrics):
    if options.layout_timeout <= 0:
        raise ValueError("--layout-timeout 须为正整数。")
    if options.no_control_table and (options.account_list or options.year_label):
        raise ValueError("不生成控制表时请移除 --account-list 和 --year-label。")
    control = _control_path(options)
    if control and control.suffix.lower() != ".xlsx":
        raise ValueError("控制表输出须为 .xlsx。")
    targets = [options.out_dir / f"{letter['meta']['number']}.docx" for letter in ready]
    _check_new([*targets, control, options.report, options.timings])
    options.out_dir.mkdir(parents=True, exist_ok=True)
    # 先在本项目独立临时目录完成整批生成和检查，失败时不把半成品当作交付。
    with tempfile.TemporaryDirectory(prefix=".bank-review-", dir=options.out_dir) as work:
        drafts = [Path(work) / target.name for target in targets]
        with _stage(metrics, "render"):
            from word_output import render_letter
            for letter, draft in _zip_strict(ready, drafts):
                render_letter(letter, options.format, draft, demo=options.demo)
        with _stage(metrics, "layout"):
            from signature_layout import check_batch
            layout = check_batch(drafts, mode=options.layout, timeout=options.layout_timeout)
        report["layout"] = layout
        metrics["layout_status"] = layout["status"]
        for field in ("structural_checked", "word_checked", "fixed", "cells_checked"):
            metrics[field] = layout[field]
        print(layout["message"], file=sys.stderr)
        if layout["status"] != "passed":
            if layout["status"] != "pending" or options.layout == "word":
                raise ValueError("版式检查未通过，本次未发布复核稿。")
            print("本次只输出待复核稿，尚未通过 Word 实际版式检查。", file=sys.stderr)
        files = list(_zip_strict(drafts, targets))
        if control:
            with _stage(metrics, "control"):
                staged_control = Path(work) / "control.xlsx"
                report["control"] = _write_control_table(options, report, staged_control)
                metrics["control_rows"] = report["control"]["rows"]
                files.append((staged_control, control))
        with _stage(metrics, "publish"):
            _publish(files, metrics)
    print(f"本次生成 {metrics['generated']} 份 Word 复核稿。")
    if control:
        print(f"同步生成 3-8-2 控制表，含 {metrics['control_rows']} 个账户。")


def _run(options, metrics):
    with _stage(metrics, "inputs"):
        answers = json.loads(options.answers.read_text(encoding="utf-8-sig"), object_pairs_hook=_unique_keys,
                             parse_constant=_invalid_constant) if options.answers else {}
        if not isinstance(answers, dict):
            raise ValueError("确认记录须为 JSON 对象。")
        paths, answers = _prepare_inputs(options.excel, answers)
    with _stage(metrics, "preflight"):
        report = preflight(paths, options.format, options.supplement, answers)
    ready = [] if report["issues"] else [letter for letter in report["letters"] if letter["status"] == "可生成"]
    total = len(report["letters"])
    metrics.update(letters=total, ready=len(ready), global_issues=len(report["issues"]))
    print(f"格式{options.format}预检：识别 {total} 份，可生成 {len(ready)} 份，待补或确认 {total - len(ready)} 份。")
    default_count = sum(len(letter["blank_defaults"]) for letter in report["letters"])
    metrics["blank_defaults"] = default_count
    if default_count:
        print(f"格式一明细共 {default_count} 格按规则使用空白默认值。请在私有预检报告 blank_defaults 中核对原表位置，"
              "默认值不代表原始记录。", file=sys.stderr)
    if report["issues"]:
        print("存在全局待确认项，暂停整批生成。", file=sys.stderr)
    if report["unrecognized_sheets"]:
        print(f"有 {len(report['unrecognized_sheets'])} 张可见工作表未处理，请核对范围。", file=sys.stderr)
    if any(t.get("formula_sources") for t in report["tables"]):
        print("检测到公式缓存；未重算，请核实源表及保存结果。", file=sys.stderr)
    if not options.report and (not ready or len(ready) < total):
        print("可用 --report 指定项目私有目录下的新 JSON，查看待确认项和原始坐标。", file=sys.stderr)
    try:
        if options.action == "generate" and ready:
            _generate(options, report, ready, metrics)
        elif options.action == "generate":
            print("本次生成 0 份。")
        return 0 if ready and len(ready) == total else 2
    finally:
        if options.report:
            with _stage(metrics, "report"):
                _write_json(options.report, report)


def main():
    started = STARTED if __name__ == "__main__" else perf_counter()
    options = _commands().parse_args()
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(encoding="utf-8")
    metrics = {"action": options.action, "format": options.format, "files": len(options.excel),
               "generated": 0, "stages_s": {"startup": round(perf_counter() - started, 6)}}
    status = 1
    try:
        for path in (options.report, options.timings):
            if path and path.suffix.lower() != ".json":
                raise ValueError("--report 和 --timings 须分别使用新的 .json 文件。")
        _check_new([options.timings, options.report])
        try:
            status = _run(options, metrics)
        finally:
            if options.timings:
                metrics.update(exit_code=status, total_s=round(perf_counter() - started, 6))
                _write_json(options.timings, metrics)
    except (OSError, ValueError, TypeError, ImportError, KeyError, BadZipFile, ParseError,
            OverflowError, RuntimeError) as exc:
        print(f"执行失败：{exc}", file=sys.stderr)
        return 1
    return status


if __name__ == "__main__":
    sys.exit(main())
