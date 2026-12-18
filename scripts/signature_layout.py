"""Inspect saved bank forms and, on Windows, verify them in a bounded Word worker.

OOXML checks cannot measure rendered pages. No heuristic is a substitute for Word.
Standalone invocations are read-only; generation operates on unpublished staged drafts.
"""
import argparse
import json
import os
from pathlib import Path
import subprocess
import sys
import tempfile
from zipfile import BadZipFile, ZipFile

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from lxml import etree

from formatting import ACCOUNT_KEYS, AMOUNT_KEYS, TABLE_MAX_TWIPS
from schema import ITEMS


def _text(node):
    return "".join(t.text or "" for t in node.iter(qn("w:t")))


def inspect_structure(path):
    """Check structure, not layout. Return one-based COM indices without cell contents."""
    with ZipFile(path) as package:
        if any(part.lower().endswith("vbaproject.bin") for part in package.namelist()):
            raise ValueError("只支持无宏 DOCX")
        xml = package.read("word/document.xml")
    root = etree.fromstring(xml, parser=etree.XMLParser(resolve_entities=False, no_network=True))
    body = root.find(qn("w:body"))
    if body is None or "{{" in _text(body):
        raise ValueError("正文缺失或模板占位符未替换")
    tables = body.findall(qn("w:tbl"))
    if len(tables) != 18:
        raise ValueError("应为 18 张表")
    titles = [_text(p).strip() for p in body.findall(qn("w:p"))[:2]]
    if "银行询证函（格式一）" in titles:
        fmt, signature = 1, 17
    elif "银行询证函（格式二）" in titles:
        fmt, signature = 2, 1
    else:
        raise ValueError("无法识别函证附式")
    sig = tables[signature - 1]
    rows = sig.findall(qn("w:tr"))
    if len(rows) != 2 or "预留签章" not in _text(sig) or "银行盖章" not in _text(tables[-1]):
        raise ValueError("签章或银行填列区不完整")
    def enabled(parent, tag):
        marker = parent.find(".//" + qn(tag))
        return marker is not None and marker.get(qn("w:val"), "1") not in ("0", "false", "off")

    if any(not enabled(r, "w:cantSplit") for r in rows) or not all(
            enabled(p, "w:keepNext") for p in rows[0].iter(qn("w:p"))):
        raise ValueError("缺少签章区不拆行或与下段同页保护")
    heading = next((p for p in body.findall(qn("w:p")) if _text(p).strip() == "以下由被询证银行填列"), None)
    if heading is None or not enabled(heading, "w:pageBreakBefore"):
        raise ValueError("银行填列区未另页")
    targets = []
    for table_no, (code, (_, fields)) in enumerate(ITEMS.items(), fmt):
        table = tables[table_no - 1]
        grid = table.find(qn("w:tblGrid"))
        widths = [int(c.get(qn("w:w"), "0")) for c in grid] if grid is not None else []
        if len(widths) != len(fields) or min(widths) <= 0 or sum(widths) > TABLE_MAX_TWIPS:
            raise ValueError(f"第 {code} 项列数或可打印宽度异常")
        if table.find(".//" + qn("w:tblpPr")) is not None:
            raise ValueError(f"第 {code} 项有浮动定位，可能覆盖正文或页脚")
        rows = table.findall(qn("w:tr"))
        header = int(code != "14")
        if len(rows) <= header or any(len(r.findall(qn("w:tc"))) != len(fields) for r in rows):
            raise ValueError(f"第 {code} 项表格不完整")
        for row in rows[header:]:
            if not enabled(row, "w:cantSplit"):
                raise ValueError(f"第 {code} 项缺少不拆行设置")
            for run in row.iter(qn("w:r")):
                if _text(run).strip():
                    size = run.find(".//" + qn("w:sz"))
                    if size is None or int(size.get(qn("w:val"), "0")) < 21:
                        raise ValueError(f"第 {code} 项填写内容小于五号")
        if not header:
            continue
        for col, cell in enumerate(rows[0].findall(qn("w:tc")), 1):
            label = "".join(_text(cell).split())
            if not any(key in label for key in ACCOUNT_KEYS + AMOUNT_KEYS):
                continue
            for row, tr in enumerate(rows[1:], 2):
                tc = tr.findall(qn("w:tc"))[col - 1]
                if not _text(tc).strip():
                    continue
                if any(True for _ in tc.iter(qn("w:br"), qn("w:cr"))) or len(tc.findall(qn("w:p"))) > 1:
                    raise ValueError(f"第 {code} 项第 {row} 行第 {col} 列有硬换行")
                targets.append((table_no, row, col))
    return {"signature": signature, "targets": targets}


def insert_signature_page_break(path, signature_index=None):
    """Never replace a populated paragraph (format two may end in authorization text)."""
    path = Path(path)
    index = signature_index or inspect_structure(path)["signature"]
    document = Document(path)
    sig = document.tables[index - 1]._tbl
    if "预留签章" not in _text(sig):
        raise ValueError("签章表位置不符")
    previous = sig.getprevious()
    if previous is None or previous.tag != qn("w:p") or _text(previous).strip():
        previous = OxmlElement("w:p")
        sig.addprevious(previous)
    if any(br.get(qn("w:type")) == "page" for br in previous.iter(qn("w:br"))):
        return False
    run = OxmlElement("w:r")
    br = OxmlElement("w:br")
    br.set(qn("w:type"), "page")
    run.append(br)
    previous.append(run)
    with tempfile.NamedTemporaryFile(dir=path.parent, suffix=".docx", delete=False) as stream:
        candidate = Path(stream.name)
    try:
        document.save(candidate)
        inspect_structure(candidate)
        os.replace(candidate, path)
    finally:
        candidate.unlink(missing_ok=True)
    return True


def _word_batch(jobs, timeout, repair):
    """Send paths via stdin, not a shell command. One private Word instance per batch."""
    worker = Path(__file__).with_name("check_layout_word.py")
    proc = subprocess.run([sys.executable, "-B", str(worker), "--worker"],
                          input=json.dumps({"jobs": jobs, "repair": repair}).encode("utf-8"),
                          capture_output=True, check=True, timeout=timeout)
    return json.loads(proc.stdout)


def check_batch(paths, mode="auto", timeout=120, *, repair=True):
    """Return aggregate results only. 'passed' requires native Word evidence for every file."""
    if mode not in ("auto", "structural", "word") or timeout <= 0:
        raise ValueError("版式检查方式或超时参数不正确")
    result = {"mode": mode, "structural_checked": 0, "word_checked": 0, "fixed": 0,
              "cells_checked": 0, "errors": []}

    def done(status, message):
        result.update(status=status, message=message)
        return result

    jobs = []
    for n, path in enumerate(paths, 1):
        try:
            job = inspect_structure(path)
            jobs.append({"path": str(Path(path).resolve()), **job})
            result["structural_checked"] += 1
        except (OSError, ValueError, KeyError, BadZipFile, etree.XMLSyntaxError) as exc:
            reason = str(exc) if type(exc) is ValueError else "DOCX 结构损坏或无法读取"
            result["errors"].append(f"第 {n} 份：{reason}")
    if result["errors"]:
        return done("failed", "结构检查失败：" + result["errors"][0])
    if not jobs:
        return done("failed", "没有待检查文件。")
    note = f"已检查 {len(jobs)} 份 DOCX 结构，"
    if mode == "structural":
        return done("pending", note + "未运行 Word，签章分页及关键列折行待复核。")
    if sys.platform != "win32":
        return done("pending", note + "当前平台无 Windows Word COM，实际排版待复核。")
    try:
        native = _word_batch(jobs, timeout, repair)
    except subprocess.TimeoutExpired:
        return done("pending", note + "Word 整批检查超时，未取得完整结果，请复核。")
    except (OSError, subprocess.SubprocessError, ValueError):
        return done("pending", note + "Word 检查进程未返回有效结果，请检查 Word 和 pywin32。")
    for key in ("word_checked", "fixed", "cells_checked", "errors"):
        result[key] = native[key]
    if result["errors"]:
        return done("failed", "Word 排版检查失败：" + result["errors"][0])
    if (result["word_checked"] != len(jobs)
            or result["cells_checked"] != sum(len(job["targets"]) for job in jobs)
            or not native.get("complete")):
        return done("pending", note + "Word 未完成全部检查，请在安装 Word 和 pywin32 的 Windows 上复核。")
    return done("passed", f"Word 已检查 {len(jobs)} 份签章分页和 {result['cells_checked']} 个关键单元格；"
                f"补分页并复查 {result['fixed']} 份。其他内容仍需项目组复核。")


def main(paths=None):
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(encoding="utf-8")
    parser = argparse.ArgumentParser(description="只读检查 DOCX 结构及 Word 签章分页、关键列折行")
    parser.add_argument("paths", nargs="+")
    parser.add_argument("--layout", choices=("auto", "structural", "word"), default="word")
    parser.add_argument("--layout-timeout", type=int, default=120)
    args = parser.parse_args(paths)
    result = check_batch(args.paths, args.layout, args.layout_timeout, repair=False)
    print(result["message"])
    return {"passed": 0, "pending": 2, "failed": 1}[result["status"]]


if __name__ == "__main__":
    sys.exit(main())
