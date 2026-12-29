#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Extract plain text with location markers from PDF / DOCX / MD / TXT / clipboard.

Usage:
  python extract_material.py "<file>"
  python extract_material.py                 # read Windows clipboard
  python extract_material.py "<file>" --out "<utf8.txt>" --max-chars 30000
"""
import argparse
import os
import subprocess
import sys
import tempfile
from pathlib import Path

os.environ.setdefault("PYTHONIOENCODING", "utf-8")
if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
if hasattr(sys.stderr, "reconfigure"):
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")


def read_clipboard():
    if os.name == "nt":
        fd, tmp = tempfile.mkstemp(suffix=".txt")
        os.close(fd)
        try:
            # PowerShell 5.1 pipe is GBK; write UTF-8 to a file instead of decoding stdout.
            ps = ("Get-Clipboard -Raw | Set-Content -LiteralPath '%s' -Encoding UTF8" %
                  tmp.replace("'", "''"))
            subprocess.run(["powershell", "-NoProfile", "-NonInteractive", "-Command", ps],
                           capture_output=True, timeout=30)
            return Path(tmp).read_text(encoding="utf-8-sig", errors="replace"), "剪贴板"
        finally:
            if os.path.exists(tmp):
                os.remove(tmp)
    for cmd in (["pbpaste"], ["xclip", "-o", "-selection", "clipboard"], ["xsel", "-ob"]):
        try:
            out = subprocess.run(cmd, capture_output=True, timeout=10).stdout
            if out:
                return out.decode("utf-8", errors="replace"), "剪贴板"
        except (OSError, subprocess.SubprocessError):
            continue
    raise RuntimeError("无法读取剪贴板，请直接把文本粘贴到对话中。")


def extract_pdf(path):
    try:
        from pypdf import PdfReader
    except ImportError:
        raise RuntimeError("缺少 pypdf，请改用 workbuddy-pdf 技能读取此 PDF。")
    try:
        reader = PdfReader(str(path))
        if getattr(reader, "is_encrypted", False):
            try:
                reader.decrypt("")
            except Exception:
                raise RuntimeError("PDF 已加密，请提供密码或改用 workbuddy-pdf 技能。")
    except RuntimeError:
        raise
    except Exception as exc:
        raise RuntimeError("PDF 无法打开：%s" % exc)
    parts = []
    for i, page in enumerate(reader.pages, start=1):
        try:
            text = (page.extract_text() or "").strip()
        except Exception:
            text = ""
        parts.append("===== 第 %d 页 =====\n%s" % (i, text))
    body = "\n\n".join(parts)
    if len(body.replace("=====", "").strip()) < 20:
        raise RuntimeError("PDF 文字提取为空，可能是扫描件或纯图片，请先 OCR 或直接粘贴文本。")
    return body, path.name


def extract_docx(path):
    try:
        from docx import Document
        from docx.oxml.ns import qn
    except ImportError:
        raise RuntimeError("缺少 python-docx，请改用 pandoc 或另存为 .md / .txt。")
    try:
        doc = Document(str(path))
    except Exception as exc:
        raise RuntimeError("DOCX 无法打开：%s" % exc)
    lines = []
    for child in doc.element.body.iterchildren():
        if child.tag == qn("w:p"):
            text = "".join(n.text or "" for n in child.iter(qn("w:t"))).strip()
            if text:
                lines.append(text)
        elif child.tag == qn("w:tbl"):
            for tr in child.findall(qn("w:tr")):
                cells = ["".join(n.text or "" for n in tc.iter(qn("w:t"))).strip()
                         for tc in tr.findall(qn("w:tc"))]
                if any(cells):
                    lines.append(" | ".join(cells))
    return "\n".join(lines), path.name


def extract_plain(path):
    raw = path.read_bytes()
    for enc in ("utf-8-sig", "gbk", "utf-16"):
        try:
            return raw.decode(enc), path.name
        except UnicodeDecodeError:
            continue
    return raw.decode("utf-8", errors="replace"), path.name


def main():
    p = argparse.ArgumentParser(description="提取 PDF/Word/MD/TXT/剪贴板纯文本供逻辑训练使用")
    p.add_argument("path", nargs="?", default=None, help="文件路径；省略或传 - 时读取剪贴板")
    p.add_argument("--out", default=None, help="输出到 UTF-8 文件；省略则打印到标准输出")
    p.add_argument("--max-chars", type=int, default=40000, help="最大输出字符数，默认 40000")
    args = p.parse_args()

    try:
        if args.path is None or args.path == "-":
            text, source = read_clipboard()
        else:
            path = Path(args.path).expanduser()
            if not path.is_file():
                raise RuntimeError("文件不存在：%s" % path)
            ext = path.suffix.lower()
            if ext == ".pdf":
                text, source = extract_pdf(path)
            elif ext == ".docx":
                text, source = extract_docx(path)
            elif ext in (".md", ".markdown", ".txt", ".csv", ".json", ".log"):
                text, source = extract_plain(path)
            elif ext == ".doc":
                raise RuntimeError("旧版 .doc 不支持直接提取，请另存为 .docx / .md 或复制文本。")
            else:
                raise RuntimeError("暂不支持的格式：%s（支持 pdf / docx / md / txt / 剪贴板）" % ext)
    except RuntimeError as exc:
        print("提取失败：%s" % exc, file=sys.stderr)
        sys.exit(2)

    text = text.strip()
    if not text:
        print("提取失败：内容为空。", file=sys.stderr)
        sys.exit(2)

    truncated = False
    if args.max_chars > 0 and len(text) > args.max_chars:
        text = text[:args.max_chars]
        truncated = True
    header = "【来源：%s】" % source
    footer = "\n\n……（已截断至 %d 字，请按需分段读取）" % args.max_chars if truncated else ""
    output = header + "\n" + text + footer
    if args.out:
        out = Path(args.out).expanduser()
        out.parent.mkdir(parents=True, exist_ok=True)
        out.write_text(output, encoding="utf-8")
        print("已提取到 %s（%d 字，来源：%s）" % (out, len(text), source))
    else:
        print(output)
        if truncated:
            print("\n提示：内容已截断，长文可先用 --max-chars 分片或按章节读取。", file=sys.stderr)


if __name__ == "__main__":
    main()
