#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
dayan-year-end-review 内置零依赖办公文档文本提取器（纯 Python 标准库实现）
支持提取：.docx (Word) / .xlsx (Excel) / .pptx (PPT) / .csv / .txt / .md

用法：
  python scripts/extract_doc.py 周报汇总.docx 业绩表.xlsx
"""

from __future__ import annotations

import csv
import re
import sys
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from typing import List


def extract_docx(path: Path) -> str:
    lines: List[str] = []
    with zipfile.ZipFile(path, "r") as zf:
        if "word/document.xml" not in zf.namelist():
            return ""
        root = ET.fromstring(zf.read("word/document.xml"))
        for elem in root.iter():
            tag = elem.tag.split("}")[-1]
            if tag == "p":
                texts = [
                    t.text for t in elem.iter() if t.tag.endswith("}t") and t.text
                ]
                s = "".join(texts).strip()
                if s:
                    lines.append(s)
    return "\n".join(lines)


def extract_xlsx(path: Path) -> str:
    out: List[str] = []
    with zipfile.ZipFile(path, "r") as zf:
        names = set(zf.namelist())
        shared: List[str] = []
        if "xl/sharedStrings.xml" in names:
            sroot = ET.fromstring(zf.read("xl/sharedStrings.xml"))
            for si in sroot.iter():
                if si.tag.endswith("}si"):
                    txt = "".join(
                        t.text for t in si.iter() if t.tag.endswith("}t") and t.text
                    )
                    shared.append(txt)

        sheet_files = sorted(
            n for n in names if n.startswith("xl/worksheets/sheet") and n.endswith(".xml")
        )
        for sf in sheet_files:
            out.append(f"--- [{sf.split('/')[-1]}] ---")
            wroot = ET.fromstring(zf.read(sf))
            for row in wroot.iter():
                if not row.tag.endswith("}row"):
                    continue
                vals: List[str] = []
                for c in row:
                    if not c.tag.endswith("}c"):
                        continue
                    ctype = c.attrib.get("t", "")
                    v_text = ""
                    for child in c:
                        ctag = child.tag.split("}")[-1]
                        if ctag == "v" and child.text is not None:
                            if ctype == "s":
                                idx = int(child.text)
                                v_text = shared[idx] if 0 <= idx < len(shared) else child.text
                            else:
                                v_text = child.text
                        elif ctag == "is":
                            v_text = "".join(
                                t.text for t in child.iter() if t.tag.endswith("}t") and t.text
                            )
                    vals.append(v_text.strip())
                if any(vals):
                    out.append(" | ".join(vals))
    return "\n".join(out)


def extract_pptx(path: Path) -> str:
    out: List[str] = []
    with zipfile.ZipFile(path, "r") as zf:
        slides = sorted(
            (n for n in zf.namelist() if re.match(r"ppt/slides/slide\d+\.xml$", n)),
            key=lambda s: int(re.findall(r"\d+", s)[-1]),
        )
        for idx, sf in enumerate(slides, 1):
            sroot = ET.fromstring(zf.read(sf))
            paras: List[str] = []
            for p in sroot.iter():
                if p.tag.endswith("}p"):
                    txt = "".join(
                        t.text for t in p.iter() if t.tag.endswith("}t") and t.text
                    ).strip()
                    if txt:
                        paras.append(txt)
            if paras:
                out.append(f"--- [Slide {idx}] ---\n" + "\n".join(paras))
    return "\n".join(out)


def extract_any(path: Path) -> str:
    ext = path.suffix.lower()
    if ext == ".docx":
        return extract_docx(path)
    if ext == ".xlsx":
        return extract_xlsx(path)
    if ext == ".pptx":
        return extract_pptx(path)
    if ext == ".csv":
        for enc in ("utf-8-sig", "gbk", "utf-8"):
            try:
                with path.open("r", encoding=enc, newline="") as f:
                    rows = [" | ".join(r) for r in csv.reader(f) if any(r)]
                return "\n".join(rows)
            except UnicodeDecodeError:
                continue
    for enc in ("utf-8-sig", "gbk", "utf-16", "utf-8"):
        try:
            return path.read_text(encoding=enc)
        except UnicodeDecodeError:
            continue
    return ""


def main() -> int:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    if len(sys.argv) < 2:
        print("用法: python scripts/extract_doc.py <文件1> [文件2 ...]", file=sys.stderr)
        return 1
    for arg in sys.argv[1:]:
        p = Path(arg).resolve()
        if not p.exists():
            print(f"[跳过：找不到文件 {p}]", file=sys.stderr)
            continue
        print(f"====== 文件：{p.name} ======")
        print(extract_any(p))
        print()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
