#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
dayan-year-end-review 内置 Word (.docx) 商务排版导出器（零第三方依赖，纯 Python 标准库实现）

用法：
  python scripts/export_docx.py --in 总结草稿.md --out 2026年终工作总结.docx
  python scripts/export_docx.py 总结草稿.md 2026年终工作总结.docx

排版特性：
- 标准 A4 页面（上下 2.54cm / 左右 2.8cm 页边距）+ 底部自动页码（第 X 页 / 共 Y 页）
- 主标题（#）：20pt 微软雅黑加粗居中，深海蓝 #1A365D
- 副标题/汇报信息栏（@subtitle: 或紧随主标题的汇报信息行）：10.5pt 居中 + 深蓝商务底部分隔线
- 年度总述导语框（正文首个 > 引用块）：浅蓝灰底纹 #F2F6FC + 左侧深蓝粗竖线
- 一级大标题（##）：14pt 微软雅黑加粗 #1F4E79 + 底部细分隔线 + 防孤行（keepNext）
- 二级子标题（###）：12pt 微软雅黑加粗 #1E293B + 防孤行（keepNext）
- 上下文正文段落：11pt 微软雅黑 + Calibri，1.5 倍行距，标准首行缩进 2 字符，重点词句加粗
- 有序/无序列表：自动悬挂缩进，序号与圆点深蓝加粗
- 智能表格：100% 页面等宽、按内容长度智能分配列宽、深海蓝白字跨页重复表头、斑马纹交替行
- 待补数据高亮：所有 [待补充...] / [待向...] / [待核实...] 自动渲染为亮黄荧光底色 + 暗红加粗字
"""

from __future__ import annotations

import argparse
import datetime as dt
import html
import os
import re
import sys
import zipfile
from pathlib import Path
from typing import List, Optional, Tuple

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

# A4 页面可用正文宽度：11906 - 1587*2 = 8732 dxa (twips)
CONTENT_WIDTH_DXA = 8732

# 统一匹配所有 [待...] 形式的核查与待填标签（含待补充/待向/待确认闭环/待补支撑依据/待核对口径冲突等）
PLACEHOLDER_RE = re.compile(r"(\[待[^\]]{1,90}\])")
TOKEN_RE = re.compile(
    r"(\*\*\[待[^\]]{1,90}\]\*\*"
    r"|\[待[^\]]{1,90}\]"
    r"|\*\*[^*]+\*\*"
    r"|`[^`]+`)"
)


def xml_escape(text: str) -> str:
    return html.escape(text, quote=True)


def make_rpr(
    size_half_pt: int = 22,
    bold: bool = False,
    italic: bool = False,
    color: str = "262626",
    highlight: Optional[str] = None,
    shd_fill: Optional[str] = None,
    east_asia_font: str = "微软雅黑",
    ascii_font: str = "Calibri",
) -> str:
    parts = [
        "<w:rPr>",
        f'<w:rFonts w:ascii="{ascii_font}" w:hAnsi="{ascii_font}" '
        f'w:eastAsia="{east_asia_font}" w:cs="{ascii_font}"/>',
    ]
    if bold:
        parts.append("<w:b/><w:bCs/>")
    if italic:
        parts.append("<w:i/><w:iCs/>")
    if color:
        parts.append(f'<w:color w:val="{color}"/>')
    parts.append(f'<w:sz w:val="{size_half_pt}"/><w:szCs w:val="{size_half_pt}"/>')
    if highlight:
        parts.append(f'<w:highlight w:val="{highlight}"/>')
    if shd_fill:
        parts.append(f'<w:shd w:val="clear" w:color="auto" w:fill="{shd_fill}"/>')
    parts.append("</w:rPr>")
    return "".join(parts)


def make_run(
    text: str,
    size_half_pt: int = 22,
    bold: bool = False,
    italic: bool = False,
    color: str = "262626",
    highlight: Optional[str] = None,
    shd_fill: Optional[str] = None,
) -> str:
    if not text:
        return ""
    rpr = make_rpr(
        size_half_pt=size_half_pt,
        bold=bold,
        italic=italic,
        color=color,
        highlight=highlight,
        shd_fill=shd_fill,
    )
    return f'<w:r>{rpr}<w:t xml:space="preserve">{xml_escape(text)}</w:t></w:r>'


def render_inline_runs(
    text: str,
    base_size: int = 22,
    base_bold: bool = False,
    base_color: str = "262626",
    bold_color: Optional[str] = None,
) -> str:
    """解析行内 **加粗**、`标签` 与 [待补充...] 黄底红字高亮。"""
    runs: List[str] = []
    pos = 0
    for m in TOKEN_RE.finditer(text):
        if m.start() > pos:
            plain = text[pos : m.start()]
            runs.append(
                make_run(plain, size_half_pt=base_size, bold=base_bold, color=base_color)
            )
        tok = m.group(0)
        if tok.startswith("**[") and tok.endswith("]**"):
            inner = tok[2:-2]
            runs.append(
                make_run(
                    inner,
                    size_half_pt=base_size,
                    bold=True,
                    color="B91C1C",
                    highlight="yellow",
                )
            )
        elif tok.startswith("[") and tok.endswith("]") and PLACEHOLDER_RE.match(tok):
            runs.append(
                make_run(
                    tok,
                    size_half_pt=base_size,
                    bold=True,
                    color="B91C1C",
                    highlight="yellow",
                )
            )
        elif tok.startswith("**") and tok.endswith("**"):
            inner = tok[2:-2]
            # 若加粗内部还嵌套了 [待补充...]，继续拆分
            if PLACEHOLDER_RE.search(inner):
                sub_pos = 0
                for sm in PLACEHOLDER_RE.finditer(inner):
                    if sm.start() > sub_pos:
                        runs.append(
                            make_run(
                                inner[sub_pos : sm.start()],
                                size_half_pt=base_size,
                                bold=True,
                                color=bold_color or base_color,
                            )
                        )
                    runs.append(
                        make_run(
                            sm.group(0),
                            size_half_pt=base_size,
                            bold=True,
                            color="B91C1C",
                            highlight="yellow",
                        )
                    )
                    sub_pos = sm.end()
                if sub_pos < len(inner):
                    runs.append(
                        make_run(
                            inner[sub_pos:],
                            size_half_pt=base_size,
                            bold=True,
                            color=bold_color or base_color,
                        )
                    )
            else:
                runs.append(
                    make_run(
                        inner,
                        size_half_pt=base_size,
                        bold=True,
                        color=bold_color or base_color,
                    )
                )
        elif tok.startswith("`") and tok.endswith("`"):
            inner = tok[1:-1]
            runs.append(
                make_run(
                    inner,
                    size_half_pt=base_size,
                    bold=True,
                    color="1E3A8A",
                    shd_fill="EEF2F6",
                )
            )
        pos = m.end()

    if pos < len(text):
        runs.append(
            make_run(text[pos:], size_half_pt=base_size, bold=base_bold, color=base_color)
        )
    return "".join(runs)


def make_paragraph(
    runs_xml: str,
    jc: str = "both",
    before: int = 0,
    after: int = 120,
    line: int = 360,
    first_line: int = 0,
    left_ind: int = 0,
    right_ind: int = 0,
    hanging: int = 0,
    keep_next: bool = False,
    keep_lines: bool = False,
    borders_xml: str = "",
    shd_fill: Optional[str] = None,
) -> str:
    # 严格遵守 OOXML CT_PPr 元素顺序：keepNext -> keepLines -> pBdr -> shd -> spacing -> ind -> jc
    ppr = ["<w:pPr>"]
    if keep_next:
        ppr.append("<w:keepNext/>")
    if keep_lines:
        ppr.append("<w:keepLines/>")
    if borders_xml:
        ppr.append(f"<w:pBdr>{borders_xml}</w:pBdr>")
    if shd_fill:
        ppr.append(f'<w:shd w:val="clear" w:color="auto" w:fill="{shd_fill}"/>')
    ppr.append(
        f'<w:spacing w:before="{before}" w:after="{after}" w:line="{line}" w:lineRule="auto"/>'
    )
    if first_line or left_ind or right_ind or hanging:
        ind_attrs = []
        if left_ind:
            ind_attrs.append(f'w:left="{left_ind}"')
        if right_ind:
            ind_attrs.append(f'w:right="{right_ind}"')
        if hanging:
            ind_attrs.append(f'w:hanging="{hanging}"')
        elif first_line:
            ind_attrs.append(f'w:firstLine="{first_line}"')
        ppr.append(f'<w:ind {" ".join(ind_attrs)}/>')
    if jc:
        ppr.append(f'<w:jc w:val="{jc}"/>')
    ppr.append("</w:pPr>")
    return f'<w:p>{"".join(ppr)}{runs_xml}</w:p>'


def parse_table_row(line: str) -> List[str]:
    s = line.strip()
    if s.startswith("|"):
        s = s[1:]
    if s.endswith("|"):
        s = s[:-1]
    return [cell.strip() for cell in s.split("|")]


def is_table_separator(line: str) -> bool:
    cells = parse_table_row(line)
    if not cells:
        return False
    return all(bool(re.match(r"^:?-{2,}:?$", c)) for c in cells)


def visual_units(text: str) -> float:
    """估算中英文混合文本的等宽视觉字数（中文=1.0，大写/数字=0.58，小写/空格=0.5）。"""
    clean = re.sub(r"[*`]", "", text).strip()
    units = 0.0
    for ch in clean:
        if ord(ch) > 127:
            units += 1.0
        elif ch.isupper() or ch.isdigit():
            units += 0.60
        else:
            units += 0.50
    return units


def compute_col_widths(rows: List[List[str]], ncols: int) -> List[int]:
    """智能分配列宽：优先保障表头单行不掉孤字，再按正文内容密度分配余量。"""
    # 1. 计算表头单行保底宽度（表头 9.5pt=19 half-pt，每中文约 195 dxa + 左右边距与富余 270 dxa）
    header_row = rows[0] if rows else []
    min_widths: List[int] = []
    for c_idx in range(ncols):
        htxt = header_row[c_idx] if c_idx < len(header_row) else ""
        h_units = max(visual_units(htxt), 2.5)
        # 若表头在 10 个视觉字以内，保底单行排开不折行；超长表头给足均衡双行宽度
        if h_units <= 10.5:
            need = int(round(h_units * 198 + 270))
        else:
            need = int(round((h_units / 2.0 + 1.0) * 198 + 270))
        min_widths.append(max(960, need))

    # 同时检查第一列若为短标签列（如“短视频获客”“剪辑产能”≤5字），保底不掉单字
    if ncols >= 2 and len(rows) > 1:
        col0_max = max(
            (visual_units(r[0]) for r in rows[1:] if len(r) > 0), default=0.0
        )
        if 0 < col0_max <= 5.5:
            min_widths[0] = max(min_widths[0], int(round(col0_max * 195 + 260)))

    sum_min = sum(min_widths)
    if sum_min >= CONTENT_WIDTH_DXA:
        # 按比例压缩至总宽
        scale = CONTENT_WIDTH_DXA / float(sum_min)
        widths = [max(780, int(round(w * scale))) for w in min_widths]
        widths[-1] += CONTENT_WIDTH_DXA - sum(widths)
        return widths

    # 2. 剩余可用宽度按各列正文内容长度权重分配
    rem = CONTENT_WIDTH_DXA - sum_min
    body_weights = [1.0] * ncols
    for row in rows[1:]:
        for c_idx in range(min(ncols, len(row))):
            u = min(max(visual_units(row[c_idx]), 2.0), 32.0)
            body_weights[c_idx] = max(body_weights[c_idx], u)

    # 让长文本列拿更多余量，短标签列少拿余量
    adj = [max(0.2, (w ** 0.85) - 2.0) for w in body_weights]
    total_adj = sum(adj) or 1.0
    widths = [
        min_widths[i] + int(round(rem * (adj[i] / total_adj))) for i in range(ncols)
    ]
    widths[-1] += CONTENT_WIDTH_DXA - sum(widths)
    return widths


def render_table(table_lines: List[str]) -> str:
    parsed_rows: List[List[str]] = []
    for ln in table_lines:
        if is_table_separator(ln):
            continue
        parsed_rows.append(parse_table_row(ln))
    if not parsed_rows:
        return ""

    ncols = max(len(r) for r in parsed_rows)
    col_widths = compute_col_widths(parsed_rows, ncols)

    grid_cols = "".join(f'<w:gridCol w:w="{w}"/>' for w in col_widths)
    borders = (
        '<w:tblBorders>'
        '<w:top w:val="single" w:sz="8" w:space="0" w:color="1F4E79"/>'
        '<w:left w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>'
        '<w:bottom w:val="single" w:sz="8" w:space="0" w:color="1F4E79"/>'
        '<w:right w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>'
        '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>'
        '<w:insideV w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>'
        "</w:tblBorders>"
    )
    cell_mar = (
        "<w:tblCellMar>"
        '<w:top w:w="105" w:type="dxa"/>'
        '<w:left w:w="115" w:type="dxa"/>'
        '<w:bottom w:w="105" w:type="dxa"/>'
        '<w:right w:w="115" w:type="dxa"/>'
        "</w:tblCellMar>"
    )
    tbl_pr = (
        "<w:tblPr>"
        f'<w:tblW w:w="{CONTENT_WIDTH_DXA}" w:type="dxa"/>'
        '<w:jc w:val="center"/>'
        f"{borders}"
        '<w:tblLayout w:type="fixed"/>'
        f"{cell_mar}"
        "</w:tblPr>"
    )

    tr_xml_list: List[str] = []
    for r_idx, row in enumerate(parsed_rows):
        is_header = r_idx == 0
        tr_pr = (
            "<w:trPr><w:cantSplit/><w:tblHeader/></w:trPr>"
            if is_header
            else "<w:trPr><w:cantSplit/></w:trPr>"
        )
        bg_fill = "1F4E79" if is_header else ("FFFFFF" if r_idx % 2 == 1 else "F4F7FB")

        tc_list: List[str] = []
        for c_idx in range(ncols):
            cell_text = row[c_idx] if c_idx < len(row) else ""
            w_dxa = col_widths[c_idx]
            tc_pr = (
                "<w:tcPr>"
                f'<w:tcW w:w="{w_dxa}" w:type="dxa"/>'
                f'<w:shd w:val="clear" w:color="auto" w:fill="{bg_fill}"/>'
                '<w:vAlign w:val="center"/>'
                "</w:tcPr>"
            )
            if is_header:
                clean_hdr = cell_text.replace("**", "")
                runs = make_run(clean_hdr, size_half_pt=19, bold=True, color="FFFFFF")
                p_jc = "center" if visual_units(clean_hdr) <= 5.5 else "left"
                p_xml = make_paragraph(
                    runs, jc=p_jc, before=20, after=20, line=280, keep_lines=True
                )
            else:
                runs = render_inline_runs(
                    cell_text, base_size=19, base_color="1E293B", bold_color="0F2942"
                )
                p_xml = make_paragraph(runs, jc="left", before=20, after=20, line=300)
            tc_list.append(f"<w:tc>{tc_pr}{p_xml}</w:tc>")

        tr_xml_list.append(f'<w:tr>{tr_pr}{"".join(tc_list)}</w:tr>')

    # 表格后留一行紧凑空距防止粘连
    spacer = make_paragraph("", jc="left", before=0, after=80, line=240)
    return f'<w:tbl>{tbl_pr}<w:tblGrid>{grid_cols}</w:tblGrid>{"".join(tr_xml_list)}</w:tbl>{spacer}'


def render_blockquote(quote_lines: List[str], is_audit_box: bool) -> str:
    """渲染导语摘要卡片或文末自检核验卡（整卡绑定防跨页劈裂）。"""
    xml_items: List[str] = []
    n = len(quote_lines)
    for idx, qline in enumerate(quote_lines):
        before = 110 if idx == 0 else 36
        after = 110 if idx == n - 1 else 36
        # 非末行全部加 keep_next，所有行加 keep_lines，严禁一个卡片框在页底被劈成两半
        keep_with_next = idx < (n - 1)
        if is_audit_box:
            bdr = (
                '<w:top w:val="single" w:sz="4" w:space="6" w:color="CBD5E1"/>'
                '<w:left w:val="single" w:sz="12" w:space="10" w:color="64748B"/>'
                '<w:bottom w:val="single" w:sz="4" w:space="6" w:color="CBD5E1"/>'
                '<w:right w:val="single" w:sz="4" w:space="6" w:color="CBD5E1"/>'
            )
            runs = render_inline_runs(
                qline, base_size=19, base_color="475569", bold_color="1E293B"
            )
            xml_items.append(
                make_paragraph(
                    runs,
                    jc="left",
                    before=before,
                    after=after,
                    line=300,
                    left_ind=180,
                    right_ind=180,
                    keep_next=keep_with_next,
                    keep_lines=True,
                    borders_xml=bdr,
                    shd_fill="F8FAFC",
                )
            )
        else:
            bdr = (
                '<w:top w:val="none"/>'
                '<w:left w:val="single" w:sz="24" w:space="12" w:color="1F4E79"/>'
                '<w:bottom w:val="none"/>'
                '<w:right w:val="none"/>'
            )
            runs = render_inline_runs(
                qline, base_size=21, base_color="1E293B", bold_color="1A365D"
            )
            xml_items.append(
                make_paragraph(
                    runs,
                    jc="both",
                    before=before,
                    after=after,
                    line=340,
                    left_ind=200,
                    right_ind=180,
                    keep_next=keep_with_next,
                    keep_lines=True,
                    borders_xml=bdr,
                    shd_fill="F2F6FC",
                )
            )
    return "".join(xml_items)


def looks_like_subtitle(line: str) -> bool:
    s = line.strip()
    if s.lower().startswith("@subtitle:") or s.startswith("副标题："):
        return True
    if any(k in s for k in ("汇报人", "所属部门", "汇报周期", "述职人", "岗位：")) and (
        "｜" in s or "|" in s or "·" in s
    ):
        return True
    return False


def strip_subtitle_prefix(line: str) -> str:
    s = line.strip()
    if s.lower().startswith("@subtitle:"):
        s = s[len("@subtitle:") :].strip()
    elif s.startswith("副标题："):
        s = s[len("副标题：") :].strip()
    return s.strip("*").strip()


def markdown_to_body_xml(md_text: str) -> Tuple[str, str]:
    lines = md_text.replace("\r\n", "\n").replace("\r", "\n").split("\n")
    body_parts: List[str] = []
    doc_title = "年度工作总结汇报"

    seen_main_title = False
    just_saw_main_title = False
    i = 0
    n = len(lines)

    while i < n:
        raw = lines[i]
        stripped = raw.strip()

        # 空行跳过（间距由段前段后控制）
        if not stripped:
            i += 1
            continue

        # 分隔线跳过（标题自带精致边线）
        if re.match(r"^-{3,}$|^\*{3,}$|^_{3,}$", stripped):
            i += 1
            just_saw_main_title = False
            continue

        # 表格块收集
        if stripped.startswith("|") and stripped.count("|") >= 2:
            tbl_lines: List[str] = []
            while i < n and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            body_parts.append(render_table(tbl_lines))
            just_saw_main_title = False
            continue

        # 引用块收集（导语摘要框 / 自检核验框）
        if stripped.startswith(">"):
            q_lines: List[str] = []
            while i < n and lines[i].strip().startswith(">"):
                ql = re.sub(r"^>\s?", "", lines[i].strip())
                if ql:
                    q_lines.append(ql)
                i += 1
            if q_lines:
                joined = " ".join(q_lines)
                is_audit = ("去 AI 味" in joined) or ("自检" in joined) or ("防幻觉" in joined)
                body_parts.append(render_blockquote(q_lines, is_audit_box=is_audit))
            just_saw_main_title = False
            continue

        # 副标题行（@subtitle: 或紧跟主标题后的汇报信息行）
        if looks_like_subtitle(stripped) and (
            just_saw_main_title or stripped.lower().startswith("@subtitle:")
        ):
            sub_txt = strip_subtitle_prefix(stripped)
            runs = render_inline_runs(
                sub_txt, base_size=21, base_color="595959", bold_color="334155"
            )
            bottom_bdr = '<w:bottom w:val="single" w:sz="12" w:space="10" w:color="1F4E79"/>'
            body_parts.append(
                make_paragraph(
                    runs,
                    jc="center",
                    before=40,
                    after=260,
                    line=300,
                    borders_xml=bottom_bdr,
                )
            )
            just_saw_main_title = False
            i += 1
            continue

        # 标题解析
        hm = re.match(r"^(#{1,4})\s+(.+)$", stripped)
        if hm:
            level = len(hm.group(1))
            htxt = hm.group(2).strip()
            if level == 1 and not seen_main_title:
                seen_main_title = True
                just_saw_main_title = True
                doc_title = re.sub(r"[*`]", "", htxt)
                # 检查下一非空行是否有副标题；若没有，则主标题自带底部分隔线
                peek = i + 1
                while peek < n and not lines[peek].strip():
                    peek += 1
                has_sub = peek < n and looks_like_subtitle(lines[peek])
                bdr = (
                    ""
                    if has_sub
                    else '<w:bottom w:val="single" w:sz="12" w:space="10" w:color="1F4E79"/>'
                )
                runs = make_run(
                    doc_title, size_half_pt=40, bold=True, color="1A365D"
                )
                body_parts.append(
                    make_paragraph(
                        runs,
                        jc="center",
                        before=120,
                        after=80 if has_sub else 240,
                        line=360,
                        keep_next=True,
                        borders_xml=bdr,
                    )
                )
            elif level <= 2:
                # 一级大标题（如：## 一、 2026 年度核心工作成果）
                clean_h = htxt.replace("**", "")
                runs = render_inline_runs(
                    clean_h, base_size=28, base_bold=True, base_color="1F4E79"
                )
                bdr = '<w:bottom w:val="single" w:sz="6" w:space="6" w:color="CBD5E1"/>'
                body_parts.append(
                    make_paragraph(
                        runs,
                        jc="left",
                        before=300,
                        after=140,
                        line=340,
                        keep_next=True,
                        borders_xml=bdr,
                    )
                )
                just_saw_main_title = False
            elif level == 3:
                # 二级业务子标题（如：### （一） 短视频内容获客...）
                clean_h = htxt.replace("**", "")
                runs = render_inline_runs(
                    clean_h, base_size=24, base_bold=True, base_color="1E293B"
                )
                body_parts.append(
                    make_paragraph(
                        runs,
                        jc="left",
                        before=220,
                        after=90,
                        line=320,
                        keep_next=True,
                    )
                )
                just_saw_main_title = False
            else:
                clean_h = htxt.replace("**", "")
                runs = render_inline_runs(
                    clean_h, base_size=22, base_bold=True, base_color="334155"
                )
                body_parts.append(
                    make_paragraph(
                        runs,
                        jc="left",
                        before=160,
                        after=60,
                        line=320,
                        keep_next=True,
                    )
                )
                just_saw_main_title = False
            i += 1
            continue

        just_saw_main_title = False

        # 有序列表（1. xxx）
        om = re.match(r"^(\d+[\.、])\s*(.+)$", stripped)
        if om:
            num_label = om.group(1) + " "
            item_body = om.group(2)
            runs = make_run(
                num_label, size_half_pt=22, bold=True, color="1F4E79"
            ) + render_inline_runs(
                item_body, base_size=22, base_color="262626", bold_color="0F2942"
            )
            body_parts.append(
                make_paragraph(
                    runs,
                    jc="both",
                    before=40,
                    after=100,
                    line=360,
                    left_ind=440,
                    hanging=320,
                )
            )
            i += 1
            continue

        # 无序列表（- xxx / * xxx）
        um = re.match(r"^[-*•]\s+(.+)$", stripped)
        if um:
            item_body = um.group(1)
            runs = make_run(
                "•  ", size_half_pt=22, bold=True, color="1F4E79"
            ) + render_inline_runs(
                item_body, base_size=22, base_color="262626", bold_color="0F2942"
            )
            body_parts.append(
                make_paragraph(
                    runs,
                    jc="both",
                    before=30,
                    after=90,
                    line=350,
                    left_ind=420,
                    hanging=260,
                )
            )
            i += 1
            continue

        # 兼容整行粗体小标题（如 **一、xxx** 或 **（一）xxx**）
        bm = re.match(r"^\*\*([^*]+)\*\*$", stripped)
        if bm and len(bm.group(1)) <= 42:
            btxt = bm.group(1).strip()
            if re.match(r"^[一二三四五六七八九十]+[、．\.]", btxt):
                runs = make_run(btxt, size_half_pt=28, bold=True, color="1F4E79")
                bdr = '<w:bottom w:val="single" w:sz="6" w:space="6" w:color="CBD5E1"/>'
                body_parts.append(
                    make_paragraph(
                        runs,
                        jc="left",
                        before=300,
                        after=140,
                        line=340,
                        keep_next=True,
                        borders_xml=bdr,
                    )
                )
            else:
                runs = make_run(btxt, size_half_pt=24, bold=True, color="1E293B")
                body_parts.append(
                    make_paragraph(
                        runs,
                        jc="left",
                        before=200,
                        after=80,
                        line=320,
                        keep_next=True,
                    )
                )
            i += 1
            continue

        # 标准上下文正文段落（首行缩进 2 字符 = 440 twips @ 11pt）
        runs = render_inline_runs(
            stripped, base_size=22, base_color="262626", bold_color="0F2942"
        )
        body_parts.append(
            make_paragraph(
                runs,
                jc="both",
                before=0,
                after=130,
                line=360,
                first_line=440,
            )
        )
        i += 1

    sect_pr = (
        "<w:sectPr>"
        '<w:footerReference w:type="default" r:id="rIdFooter1"/>'
        '<w:pgSz w:w="11906" w:h="16838"/>'
        '<w:pgMar w:top="1440" w:right="1587" w:bottom="1440" w:left="1587" '
        'w:header="851" w:footer="992" w:gutter="0"/>'
        "</w:sectPr>"
    )
    body_xml = "".join(body_parts) + sect_pr
    return body_xml, doc_title


def build_docx(md_text: str, out_path: Path) -> None:
    body_xml, doc_title = markdown_to_body_xml(md_text)
    now_iso = dt.datetime.now(dt.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")

    content_types_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
  <Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>
  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
  <Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>
</Types>"""

    root_rels_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>
</Relationships>"""

    doc_rels_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rIdFooter1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>
</Relationships>"""

    styles_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:docDefaults>
    <w:rPrDefault>
      <w:rPr>
        <w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="微软雅黑" w:cs="Calibri"/>
        <w:color w:val="262626"/>
        <w:sz w:val="22"/>
        <w:szCs w:val="22"/>
        <w:lang w:val="en-US" w:eastAsia="zh-CN" w:bidi="ar-SA"/>
      </w:rPr>
    </w:rPrDefault>
    <w:pPrDefault>
      <w:pPr>
        <w:spacing w:after="120" w:line="360" w:lineRule="auto"/>
      </w:pPr>
    </w:pPrDefault>
  </w:docDefaults>
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
    <w:name w:val="Normal"/>
    <w:qFormat/>
  </w:style>
</w:styles>"""

    footer_rpr = make_rpr(size_half_pt=18, color="8C8C8C")
    footer1_xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:ftr xmlns:w="{W_NS}">
  <w:p>
    <w:pPr><w:jc w:val="center"/></w:pPr>
    <w:r>{footer_rpr}<w:t xml:space="preserve">第 </w:t></w:r>
    <w:r>{footer_rpr}<w:fldChar w:fldCharType="begin"/></w:r>
    <w:r>{footer_rpr}<w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>
    <w:r>{footer_rpr}<w:fldChar w:fldCharType="separate"/></w:r>
    <w:r>{footer_rpr}<w:t>1</w:t></w:r>
    <w:r>{footer_rpr}<w:fldChar w:fldCharType="end"/></w:r>
    <w:r>{footer_rpr}<w:t xml:space="preserve"> 页 / 共 </w:t></w:r>
    <w:r>{footer_rpr}<w:fldChar w:fldCharType="begin"/></w:r>
    <w:r>{footer_rpr}<w:instrText xml:space="preserve"> NUMPAGES </w:instrText></w:r>
    <w:r>{footer_rpr}<w:fldChar w:fldCharType="separate"/></w:r>
    <w:r>{footer_rpr}<w:t>1</w:t></w:r>
    <w:r>{footer_rpr}<w:fldChar w:fldCharType="end"/></w:r>
    <w:r>{footer_rpr}<w:t xml:space="preserve"> 页</w:t></w:r>
  </w:p>
</w:ftr>"""

    document_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        f'<w:document xmlns:w="{W_NS}" xmlns:r="{R_NS}">'
        f"<w:body>{body_xml}</w:body>"
        "</w:document>"
    )

    core_xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
  xmlns:dc="http://purl.org/dc/elements/1.1/"
  xmlns:dcterms="http://purl.org/dc/terms/"
  xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
  <dc:title>{xml_escape(doc_title)}</dc:title>
  <dc:creator>dayan-year-end-review Skill</dc:creator>
  <dcterms:created xsi:type="dcterms:W3CDTF">{now_iso}</dcterms:created>
  <dcterms:modified xsi:type="dcterms:W3CDTF">{now_iso}</dcterms:modified>
</cp:coreProperties>"""

    app_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">
  <Application>dayan-year-end-review Skill Exporter</Application>
</Properties>"""

    out_path.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(out_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types_xml)
        zf.writestr("_rels/.rels", root_rels_xml)
        zf.writestr("word/_rels/document.xml.rels", doc_rels_xml)
        zf.writestr("word/document.xml", document_xml)
        zf.writestr("word/styles.xml", styles_xml)
        zf.writestr("word/footer1.xml", footer1_xml)
        zf.writestr("docProps/core.xml", core_xml)
        zf.writestr("docProps/app.xml", app_xml)


def main() -> int:
    parser = argparse.ArgumentParser(
        description="将年终总结 Markdown 一键转换为正式商务排版的 Word (.docx) 文档"
    )
    parser.add_argument("pos_in", nargs="?", help="输入 Markdown 文件路径")
    parser.add_argument("pos_out", nargs="?", help="输出 .docx 文件路径")
    parser.add_argument("--in", dest="opt_in", help="输入 Markdown 文件路径")
    parser.add_argument("--out", dest="opt_out", help="输出 .docx 文件路径")
    args = parser.parse_args()

    in_file = args.opt_in or args.pos_in
    out_file = args.opt_out or args.pos_out
    if not in_file:
        parser.error("请提供输入 Markdown 文件路径（--in input.md）")

    in_path = Path(in_file).resolve()
    if not in_path.exists():
        print(f"错误：找不到输入文件 {in_path}", file=sys.stderr)
        return 1

    if out_file:
        out_path = Path(out_file).resolve()
    else:
        out_path = in_path.with_suffix(".docx")

    md_text = in_path.read_text(encoding="utf-8")
    build_docx(md_text, out_path)
    print(f"✓ 已生成正式排版 Word 文档：{out_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
