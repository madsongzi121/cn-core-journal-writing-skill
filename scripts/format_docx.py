#!/usr/bin/env python3
"""把综述 Markdown 转成符合出版社/学位论文规范的 Word 文档（兼容 macOS / Windows）。

排版规范（GB/T 7714 + 中文期刊通用，见 skills/07-排版输出.md）：
- 纸张：A4（21.0×29.7cm），页边距上下 2.54cm、左右 3.0cm
- 页脚：居中页码「— 1 —」，宋体小五(9pt)
- 主标题：黑体三号(16pt)加粗居中（大纲级别 0）；副标题：宋体四号(14pt)居中（非标题样式）
- 一级标题（##，如 1/2/3…、参考文献）：黑体四号(14pt)加粗，大纲级别 1
- 二级标题（###，如 2.1…）：黑体小四(12pt)加粗，大纲级别 2
- 三级标题（####，如 2.1.1…）：宋体五号(10.5pt)加粗，大纲级别 3
- 摘要/关键词：标签加粗、正文宋体五号(10.5pt)
- 正文：宋体五号(10.5pt)，首行缩进 2 字符（firstLineChars），1.5 倍行距，两端对齐；支持行内 **加粗**
- 正文引用角标 [n] / [n,m] / [n-m]：右上标
- 表格：规范三线表（顶线/栏目线/底线，无竖线，无多余横线），支持带表题或无表题 Markdown 表格
- 参考文献：GB/T 7714，[n] 悬挂缩进 2 字符，宋体小五(9pt)

用法:
  macOS / Linux: python3 format_docx.py <综述.md> <输出.docx>
  Windows:       python format_docx.py <综述.md> <输出.docx>
"""

from __future__ import annotations

import re
import sys
from pathlib import Path

import docx
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

SONG = "宋体"
HEI = "黑体"
TIMES = "Times New Roman"

# [n]、[n,m]、[n-m]、[n–m] 引用角标与行内 **加粗**
CITE_RE = re.compile(r"(\[\d+(?:[-–—,]\d+)*\])")
BOLD_RE = re.compile(r"(\*\*[^*]+\*\*)")


def set_font(run, east=SONG, ascii_=TIMES, size=10.5, bold=False,
             superscript=False):
    run.font.name = ascii_
    run.font.size = Pt(size)
    run.font.bold = bold
    if superscript:
        run.font.superscript = True
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = rpr.makeelement(qn("w:rFonts"), {})
        rpr.append(rfonts)
    rfonts.set(qn("w:ascii"), ascii_)
    rfonts.set(qn("w:hAnsi"), ascii_)
    rfonts.set(qn("w:eastAsia"), east)
    rfonts.set(qn("w:cs"), ascii_)


def _set_indent(p, first_line_chars=0, hanging_chars=0, size=10.5):
    """按“字符”设置首行缩进 / 悬挂缩进（改字号自动随动）。"""
    ppr = p._p.get_or_add_pPr()
    ind = ppr.find(qn("w:ind"))
    if ind is None:
        ind = ppr.makeelement(qn("w:ind"), {})
        ppr.append(ind)
    if first_line_chars:
        ind.set(qn("w:firstLineChars"), str(first_line_chars * 100))
        ind.set(qn("w:firstLine"), str(int(first_line_chars * size * 20)))
    if hanging_chars:
        ind.set(qn("w:hangingChars"), str(hanging_chars * 100))
        ind.set(qn("w:left"), str(int(hanging_chars * size * 20)))
        ind.set(qn("w:hanging"), str(int(hanging_chars * size * 20)))


def _set_outline(p, level):
    ppr = p._p.get_or_add_pPr()
    ol = ppr.find(qn("w:outlineLvl"))
    if ol is None:
        ol = ppr.makeelement(qn("w:outlineLvl"), {})
        ppr.append(ol)
    ol.set(qn("w:val"), str(level))


def add_page_footer(section):
    """页脚居中页码「— N —」。"""
    footer = section.footer
    footer.is_linked_to_previous = False
    p = footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r1 = p.add_run("— ")
    set_font(r1, size=9)
    r = p.add_run()
    set_font(r, size=9)
    fld1 = OxmlElement("w:fldChar")
    fld1.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = " PAGE "
    fld2 = OxmlElement("w:fldChar")
    fld2.set(qn("w:fldCharType"), "end")
    r._r.append(fld1)
    r._r.append(instr)
    r._r.append(fld2)
    r2 = p.add_run(" —")
    set_font(r2, size=9)


def add_para(doc, text, size=10.5, bold=False, align=None, indent_chars=0,
             hanging_chars=0, east=SONG, line_spacing=1.5, space_after=0,
             keep_with_next=False, outline=None, cites_superscript=False):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    if align is not None:
        p.alignment = align
    else:
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    pf.keep_with_next = keep_with_next
    if indent_chars or hanging_chars:
        _set_indent(p, first_line_chars=indent_chars, hanging_chars=hanging_chars, size=size)
    if line_spacing:
        pf.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
        pf.line_spacing = line_spacing
    pf.space_after = Pt(space_after)
    if outline is not None:
        _set_outline(p, outline)
    if cites_superscript:
        for seg in BOLD_RE.split(text):
            if not seg:
                continue
            seg_bold = bold or (len(seg) > 4 and seg.startswith("**") and seg.endswith("**"))
            clean_seg = seg[2:-2] if (len(seg) > 4 and seg.startswith("**") and seg.endswith("**")) else seg
            for part in CITE_RE.split(clean_seg):
                if not part:
                    continue
                run = p.add_run(part)
                set_font(run, east=east, size=size, bold=seg_bold,
                         superscript=CITE_RE.fullmatch(part) is not None)
    else:
        run = p.add_run(text)
        set_font(run, east=east, size=size, bold=bold)
    return p


def add_mixed_para(doc, label, content, size=10.5):
    """标签加粗 + 内容常规，同一段。"""
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
    pf.line_spacing = 1.5
    r1 = p.add_run(label)
    set_font(r1, size=size, bold=True)
    r2 = p.add_run(content)
    set_font(r2, size=size, bold=False)
    return p


# ---------------------------------------------------------------------------
# 三线表渲染
# ---------------------------------------------------------------------------

def _set_border(el_pr, edge, val="single", sz=8, color="000000", space=0):
    tag = f"w:{edge}"
    b = el_pr.find(qn(tag))
    if b is None:
        b = OxmlElement(tag)
        el_pr.append(b)
    b.set(qn("w:val"), val)
    b.set(qn("w:sz"), str(sz))
    b.set(qn("w:space"), str(space))
    b.set(qn("w:color"), color)


def _set_table_borders(tbl, top_sz=12, bottom_sz=12):
    """三线表边框：顶线/底线为粗线，其余（左右/竖线/内横线）全无。"""
    tblPr = tbl._tbl.tblPr
    borders = tblPr.find(qn("w:tblBorders"))
    if borders is None:
        borders = OxmlElement("w:tblBorders")
        tblPr.append(borders)
    _set_border(borders, "top", val="single", sz=top_sz)
    _set_border(borders, "bottom", val="single", sz=bottom_sz)
    for edge in ("left", "right", "insideH", "insideV"):
        _set_border(borders, edge, val="none", sz=0)


def _set_cell_bottom_border(cell, sz=6):
    """栏目线：表头单元格底部的细线。"""
    tcPr = cell._tc.get_or_add_tcPr()
    tcBorders = tcPr.find(qn("w:tcBorders"))
    if tcBorders is None:
        tcBorders = OxmlElement("w:tcBorders")
        tcPr.append(tcBorders)
    _set_border(tcBorders, "bottom", val="single", sz=sz)


def _set_cell_valign_center(cell):
    tcPr = cell._tc.get_or_add_tcPr()
    vAlign = tcPr.find(qn("w:vAlign"))
    if vAlign is None:
        vAlign = OxmlElement("w:vAlign")
        tcPr.append(vAlign)
    vAlign.set(qn("w:val"), "center")


def _fill_cell(cell, text, size=9, bold=False, align=None):
    """填充单元格：引用角标 [n] 渲染为上标，其余常规。"""
    cell.text = ""
    p = cell.paragraphs[0]
    # 移除 cell.text="" 遗留的空 run，避免影响后续加粗/上标判断
    for r in list(p.runs):
        r._element.getparent().remove(r._element)
    pf = p.paragraph_format
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.line_spacing_rule = WD_LINE_SPACING.SINGLE
    if align is not None:
        p.alignment = align
    _set_cell_valign_center(cell)
    parts = CITE_RE.split(text)
    for part in parts:
        if not part:
            continue
        run = p.add_run(part)
        set_font(run, size=size, bold=bold,
                 superscript=CITE_RE.fullmatch(part) is not None)


def _column_align(header, values):
    """数据列对齐：数字列右对齐；长文本列（文献/方法/内容）左对齐；短标签列居中。"""
    h = header.strip()
    if all(re.fullmatch(r"[-+0-9.,%～~ ]+", v.strip()) for v in values if v.strip()):
        return WD_ALIGN_PARAGRAPH.RIGHT
    if any(k in h for k in ("文献", "题名", "方法", "内容", "说明", "摘要", "结果")):
        return WD_ALIGN_PARAGRAPH.LEFT
    return WD_ALIGN_PARAGRAPH.CENTER


def add_three_line_table(doc, caption, rows, note=None):
    """插入规范三线表。rows[0] 为表头，其余为数据行。"""
    if not rows:
        return None
    header = rows[0]
    data = rows[1:]
    ncols = len(header)
    if caption:
        add_para(doc, caption, size=10.5, bold=True,
                 align=WD_ALIGN_PARAGRAPH.CENTER, keep_with_next=True)

    tbl = doc.add_table(rows=1 + len(data), cols=ncols)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    # 固定版式，按 A4 版心分配列宽（21.0 - 6.0 = 15.0cm，取 14.6cm 内缩）
    widths = _column_widths(header, data, total=14.6)
    tblPr = tbl._tbl.tblPr
    layout = tblPr.find(qn("w:tblLayout"))
    if layout is None:
        layout = OxmlElement("w:tblLayout")
        tblPr.append(layout)
    layout.set(qn("w:type"), "fixed")
    _set_table_borders(tbl)

    # 表头：加粗居中，底框为栏目线
    for j, h in enumerate(header):
        cell = tbl.rows[0].cells[j]
        _fill_cell(cell, h, size=9, bold=True,
                   align=WD_ALIGN_PARAGRAPH.CENTER)
        _set_cell_bottom_border(cell, sz=6)
    # 数据行
    for i, row in enumerate(data, start=1):
        for j in range(ncols):
            val = row[j] if j < len(row) else ""
            align = _column_align(header[j], [r[j] for r in data if j < len(r)])
            _fill_cell(tbl.rows[i].cells[j], val, size=9, bold=False,
                       align=align)
    # 列宽
    for row in tbl.rows:
        for j, cell in enumerate(row.cells):
            cell.width = Cm(widths[j])
    # 表注
    if note:
        add_para(doc, note, size=9, align=WD_ALIGN_PARAGRAPH.LEFT, space_after=6)
    return tbl


def _column_widths(header, data, total=14.6):
    """按内容长度粗略分配列宽。"""
    ncols = len(header)
    lengths = []
    for j in range(ncols):
        col = [header[j]] + [r[j] for r in data if j < len(r)]
        lengths.append(max(len(c) for c in col))
    # 长文本列给更多宽度，短标签列压缩
    weights = [min(3.2, max(1.0, L * 0.28)) for L in lengths]
    s = sum(weights)
    return [total * w / s for w in weights]


def add_figure(doc, img_path, caption):
    """插入图片（居中、与图注同页）+ 图注（下方、加粗居中）。图片缺失时插入占位符并告警。"""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.keep_with_next = True
    p.paragraph_format.space_after = Pt(0)
    run = p.add_run()
    if Path(img_path).is_file():
        run.add_picture(str(img_path), width=Cm(11.5))
    else:
        print(f"[警告] 图片不存在，已插入占位符：{img_path}", file=sys.stderr)
        run.text = f"[缺图：{Path(img_path).name}]"
        set_font(run, size=9)
    if caption:
        add_para(doc, caption, size=10.5, bold=True,
                 align=WD_ALIGN_PARAGRAPH.CENTER, space_after=6)


# ---------------------------------------------------------------------------
# Markdown 解析
# ---------------------------------------------------------------------------

def parse_markdown(path: Path) -> dict:
    lines = path.read_text(encoding="utf-8-sig").splitlines()
    title = subtitle = abstract = keywords = None
    blocks = []  # ("heading", level, text) | ("body", text)
                 # | ("table", {"caption", "rows", "note"})
                 # | ("figure", {"path", "caption"})
    refs = []
    in_refs = False
    after_title = False
    i = 0
    n = len(lines)

    def skip_blank(j):
        while j < n and not lines[j].strip():
            j += 1
        return j

    while i < n:
        s = lines[i].strip()
        if not s or s == "---":
            i += 1
            continue

        # 图片 + 图注
        m = re.match(r"!\[([^\]]*)\]\(([^)]+)\)", s)
        if m:
            img_path = (path.parent / m.group(2)).resolve()
            j = skip_blank(i + 1)
            cap = None
            if j < n and lines[j].strip().startswith("**图"):
                cap = lines[j].strip().strip("*").strip()
                i = j + 1
            else:
                i += 1
            blocks.append(("figure", {"path": img_path, "caption": cap}))
            continue

        # 表题 + 三线表（可带表注）
        if s.startswith("**表"):
            cap = s.strip("*").strip()
            j = skip_blank(i + 1)
            rows = []
            note = None
            if j < n and lines[j].strip().startswith("|"):
                k = j
                while k < n and lines[k].strip().startswith("|"):
                    cells = [c.strip() for c in lines[k].strip().strip("|").split("|")]
                    if not (set("".join(cells)) <= set("-: ")):
                        rows.append(cells)
                    k += 1
                k = skip_blank(k)
                if k < n and lines[k].strip().startswith("注："):
                    note = lines[k].strip()
                    k += 1
                i = k
            else:
                i = j
            blocks.append(("table", {"caption": cap, "rows": rows, "note": note}))
            continue

        # 无表题的独立 Markdown 表格
        if s.startswith("|"):
            rows = []
            k = i
            while k < n and lines[k].strip().startswith("|"):
                cells = [c.strip() for c in lines[k].strip().strip("|").split("|")]
                if not (set("".join(cells)) <= set("-: ")):
                    rows.append(cells)
                k += 1
            k = skip_blank(k)
            note = None
            if k < n and lines[k].strip().startswith("注："):
                note = lines[k].strip()
                k += 1
            blocks.append(("table", {"caption": None, "rows": rows, "note": note}))
            i = k
            continue

        if s.startswith("[") and re.match(r"^\[\d+\]", s):
            in_refs = True
            refs.append(s)
            i += 1
            continue
        if s.startswith("# "):
            title = s[2:].strip()
            after_title = True
            i += 1
            continue
        # 副标题：主标题之后、摘要之前的一行「——…」纯文本（非标题样式）
        if after_title:
            if s.startswith("**摘要**") or s.startswith("**关键词**") or s.startswith("#"):
                after_title = False
            else:
                subtitle = s
                after_title = False
                i += 1
                continue
        if s.startswith("## ") and s[2:].strip().startswith("——"):
            subtitle = s[3:].strip()
            i += 1
            continue
        if s.startswith("#### "):
            blocks.append(("heading", 3, s[5:].strip()))
            i += 1
            continue
        if s.startswith("### "):
            blocks.append(("heading", 2, s[4:].strip()))
            i += 1
            continue
        if s.startswith("## "):
            heading = s[3:].strip()
            if heading.startswith("参考文献"):
                in_refs = True
                i += 1
                continue
            blocks.append(("heading", 1, heading))
            i += 1
            continue
        if s.startswith("**摘要**"):
            abstract = s.replace("**摘要**", "").lstrip("：:").strip()
            i += 1
            continue
        if s.startswith("**关键词**"):
            keywords = s.replace("**关键词**", "").lstrip("：:").strip()
            i += 1
            continue
        if in_refs:
            refs.append(s)
            i += 1
            continue
        blocks.append(("body", s))
        i += 1

    return {"title": title, "subtitle": subtitle, "abstract": abstract,
            "keywords": keywords, "blocks": blocks, "refs": refs}


def build(data: dict, out: Path):
    doc = Document()
    # Normal 样式默认字体（确保 Windows/macOS 均不回退到 Calibri）
    normal = doc.styles["Normal"]
    normal.font.name = TIMES
    normal.font.size = Pt(10.5)
    nrfonts = normal._element.get_or_add_rPr().get_or_add_rFonts()
    nrfonts.set(qn("w:ascii"), TIMES)
    nrfonts.set(qn("w:hAnsi"), TIMES)
    nrfonts.set(qn("w:eastAsia"), SONG)
    nrfonts.set(qn("w:cs"), TIMES)

    # 页面设置：A4 + 上下 2.54 / 左右 3.0 + 页脚页码
    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.top_margin = Cm(2.54)
    sec.bottom_margin = Cm(2.54)
    sec.left_margin = Cm(3.0)
    sec.right_margin = Cm(3.0)
    add_page_footer(sec)

    # 主标题：黑体三号(16pt)加粗居中，大纲级别 0
    if data["title"]:
        add_para(doc, data["title"], size=16, bold=True, east=HEI,
                 align=WD_ALIGN_PARAGRAPH.CENTER, outline=0)
    # 副标题：宋体四号(14pt)居中，非标题样式
    if data.get("subtitle"):
        add_para(doc, data["subtitle"], size=14, bold=False, east=SONG,
                 align=WD_ALIGN_PARAGRAPH.CENTER, space_after=6)
    # 摘要 / 关键词
    if data["abstract"]:
        add_mixed_para(doc, "摘要：", data["abstract"])
    if data["keywords"]:
        add_mixed_para(doc, "关键词：", data["keywords"])
    add_para(doc, "", size=10.5, line_spacing=1.0)

    # 正文各块
    for block in data["blocks"]:
        kind = block[0]
        if kind == "heading":
            level = block[1]
            if level == 1:
                add_para(doc, block[2], size=14, bold=True, east=HEI,
                         space_after=6, outline=1)
            elif level == 2:
                add_para(doc, block[2], size=12, bold=True, east=HEI,
                         space_after=3, outline=2)
            else:
                add_para(doc, block[2], size=10.5, bold=True, east=SONG,
                         space_after=3, outline=3)
        elif kind == "body":
            add_para(doc, block[1], size=10.5, indent_chars=2, cites_superscript=True)
        elif kind == "table":
            add_three_line_table(doc, block[1]["caption"],
                                 block[1]["rows"], block[1]["note"])
        elif kind == "figure":
            add_figure(doc, block[1]["path"], block[1]["caption"])

    # 参考文献：一级标题样式 + 悬挂缩进 2 字符、小五(9pt)
    if data["refs"]:
        add_para(doc, "参考文献", size=14, bold=True, east=HEI,
                 space_after=6, outline=1)
        for ref in data["refs"]:
            add_para(doc, ref, size=9, hanging_chars=2, line_spacing=1.25)

    out.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out))
    # 输出后校验：真实 Word 表格数量（禁止文本行替代表格）
    n_tbl = len(doc.tables)
    print(f"已生成: {out}")
    print(f"[校验] w:tbl 表格数量 = {n_tbl}")
    if n_tbl == 0:
        print("[校验] 提示：文档中未包含 Word 表格（w:tbl）。", file=sys.stderr)
    return out


def main():
    if hasattr(sys.stdout, "reconfigure"):
        try:
            sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass
    if len(sys.argv) < 3:
        print("用法: format_docx.py <综述.md> <输出.docx>", file=sys.stderr)
        return 2
    data = parse_markdown(Path(sys.argv[1]))
    out = build(data, Path(sys.argv[2]))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
