# -*- coding: utf-8 -*-
"""把 calibre 生成的纯文字小说 PDF 重排成干净、可编辑的 Word(.docx)。

用法:
    python tools/pdf_to_docx.py <输入.pdf> <输出.docx> [标题] [作者]

特点:
- 按 PDF 文本块重排段落，去掉页码/封面广告等噪音
- 保留斜体、粗体、上标；行尾连字符（英文硬连字符）原样保留并合并
- 跨页被截断的段落自动接回
- 章节号/章节副标题用 Heading 1/2 样式，Word 导航窗格可直接跳章
"""
import os
import re
import sys

import pymupdf
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK, WD_LINE_SPACING
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor

FONT = "Times New Roman"


def set_run_font(run, size=None, bold=None, italic=None):
    run.font.name = FONT
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = rpr.makeelement(qn("w:rFonts"), {})
        rpr.insert(0, rfonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rfonts.set(qn(attr), FONT)
    if size is not None:
        run.font.size = Pt(size)
    if bold is not None:
        run.bold = bold
    if italic is not None:
        run.italic = italic


def spans_to_runs(line):
    """一行里的 spans -> [(text, italic, bold, superscript)]"""
    out = []
    for sp in line["spans"]:
        t = sp["text"]
        if not t:
            continue
        flags = sp.get("flags", 0)
        out.append((t, bool(flags & 2), bool(flags & 16), bool(flags & 1)))
    return out


def merge_runs(runs):
    merged = []
    for text, it, bo, su in runs:
        if merged and merged[-1][1:] == (it, bo, su):
            merged[-1] = (merged[-1][0] + text, it, bo, su)
        else:
            merged.append((text, it, bo, su))
    return merged


def block_to_runs(block, line_break_marks=False):
    """把文本块里的多行合并成 runs；处理行尾连字符与标点空格。"""
    out = []
    prev_text = ""
    for li, line in enumerate(block["lines"]):
        line_text = "".join(sp["text"] for sp in line["spans"])
        if not line_text.strip():
            continue
        if li > 0 and out and prev_text:
            if line_break_marks:
                out.append(("\n", False, False, False))
            else:
                nxt = line_text.lstrip()
                if prev_text.endswith("-"):
                    sep = ""
                elif nxt[:1] in ".,;:?!)]”’":
                    sep = ""
                elif prev_text.endswith(("“", "‘", "(", "[", "—", "–")):
                    sep = ""
                else:
                    sep = " "
                if sep:
                    out.append((sep, False, False, False))
        out.extend(spans_to_runs(line))
        prev_text = line_text.rstrip()
    return merge_runs(out)


def runs_text(runs):
    return "".join(r[0] for r in runs if r[0] != "\n")


def add_runs(p, runs):
    for text, it, bo, su in runs:
        if text == "\n":
            p.add_run().add_break()
            continue
        r = p.add_run(text)
        set_run_font(r, bold=bo, italic=it)
        if su:
            r.font.superscript = True


def page_blocks(page):
    """提取一页里的文本块，带字号、首行是否缩进等信息。"""
    out = []
    d = page.get_text("dict")
    for b in d["blocks"]:
        if b.get("type") != 0:
            continue
        lines = [l for l in b["lines"] if "".join(sp["text"] for sp in l["spans"]).strip()]
        if not lines:
            continue
        plain = "".join(sp["text"] for l in lines for sp in l["spans"]).strip()
        if re.search(r"_\d{5,}_", plain):
            continue  # calibre 生成的内部编号
        max_size = max(sp["size"] for l in lines for sp in l["spans"])
        if max_size >= 19.0:
            # 标题类文本块不拆
            groups = [lines]
        else:
            # 正文块里，换行后重新出现首行缩进（x0 明显右移）就是新段落
            groups = []
            cur = []
            for li, l in enumerate(lines):
                if li > 0 and l["bbox"][0] > 88 and cur:
                    groups.append(cur)
                    cur = []
                cur.append(l)
            if cur:
                groups.append(cur)
        for g in groups:
            g_plain = "".join(sp["text"] for l in g for sp in l["spans"]).strip()
            if not g_plain or re.search(r"_\d{5,}_", g_plain):
                continue
            g_max = max(sp["size"] for l in g for sp in l["spans"])
            g_min_left = min(l["bbox"][0] for l in g)
            g_first_left = g[0]["bbox"][0]
            out.append({
                "lines": g,
                "max_size": g_max,
                "first_left": g_first_left,
                "min_left": g_min_left,
                "indented": (g_first_left - g_min_left) > 8 or g_first_left > 88,
                "plain": g_plain,
            })
    return out


def add_page_break(doc):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(0)
    r = p.add_run()
    r.add_break(WD_BREAK.PAGE)


def add_title_page(doc, title, author):
    for _ in range(6):
        doc.add_paragraph()
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(title.upper())
    set_run_font(r, size=30, bold=True)
    doc.add_paragraph()
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("A NOVEL")
    set_run_font(r, size=12)
    for _ in range(8):
        doc.add_paragraph()
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(author.upper())
    set_run_font(r, size=18)
    p.paragraph_format.page_break_before = False
    add_page_break(doc)


def add_copyright(doc, blocks):
    for b in blocks:
        runs = block_to_runs(b)
        if not runs_text(runs).strip():
            continue
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pf = p.paragraph_format
        pf.space_after = Pt(4)
        pf.line_spacing = 1.15
        for text, it, bo, su in runs:
            r = p.add_run(text)
            set_run_font(r, size=9, italic=it, bold=bo)
            if su:
                r.font.superscript = True
    add_page_break(doc)


def add_dedication(doc, blocks):
    runs = []
    for bi, b in enumerate(blocks):
        if bi > 0 and runs:
            runs.append((" ", False, False, False))
        runs.extend(block_to_runs(b))
    runs = merge_runs(runs)
    for _ in range(8):
        doc.add_paragraph()
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf = p.paragraph_format
    pf.line_spacing = 1.5
    for text, it, bo, su in runs:
        r = p.add_run(text)
        set_run_font(r, size=12, italic=True, bold=bo)
        if su:
            r.font.superscript = True
    add_page_break(doc)


def add_heading(doc, block, level):
    p = doc.add_paragraph(style="Heading %d" % level)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf = p.paragraph_format
    pf.space_before = Pt(36 if level == 1 else 6)
    pf.space_after = Pt(24 if level == 1 else 12)
    pf.keep_with_next = True
    pf.line_spacing = 1.15
    runs = block_to_runs(block, line_break_marks=True)
    for text, it, bo, su in runs:
        if text == "\n":
            p.add_run().add_break()
            continue
        r = p.add_run(text)
        set_run_font(r, size=24 if level == 1 else 16, bold=True, italic=it)
        r.font.color.rgb = RGBColor(0, 0, 0)
        if su:
            r.font.superscript = True
    return p


def add_body(doc, runs, indent):
    p = doc.add_paragraph(style="Normal")
    pf = p.paragraph_format
    pf.first_line_indent = Inches(0.32) if indent else Inches(0)
    pf.space_after = Pt(0)
    pf.line_spacing = 1.5
    pf.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    add_runs(p, runs)
    return p


def append_continuation(p, runs):
    """把一个接续块追加到上一段末尾。"""
    prev = p.text
    if not prev:
        add_runs(p, runs)
        return
    nxt = runs_text(runs).lstrip()
    sep = ""
    if prev.endswith("-"):
        sep = ""
    elif nxt[:1] in ".,;:?!)]”’":
        sep = ""
    elif prev.endswith(("“", "‘", "(", "[", "—", "–")):
        sep = ""
    else:
        sep = " "
    if sep:
        r = p.add_run(sep)
        set_run_font(r)
    add_runs(p, runs)


def convert(pdf_path, docx_path, title=None, author=None, first_page=11, last_page=289):
    src = pymupdf.open(pdf_path)
    meta = src.metadata or {}
    title = title or meta.get("title") or os.path.splitext(os.path.basename(pdf_path))[0]
    author = author or meta.get("author") or ""

    doc = Document()
    sec = doc.sections[0]
    sec.page_width = Inches(8.5)
    sec.page_height = Inches(11)
    for side in ("left_margin", "right_margin", "top_margin", "bottom_margin"):
        setattr(sec, side, Inches(1))

    normal = doc.styles["Normal"]
    normal.font.name = FONT
    normal.font.size = Pt(12)
    nrpr = normal.element.get_or_add_rPr()
    nrf = nrpr.find(qn("w:rFonts"))
    if nrf is None:
        nrf = nrpr.makeelement(qn("w:rFonts"), {})
        nrpr.insert(0, nrf)
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        nrf.set(qn(attr), FONT)
    normal.paragraph_format.line_spacing = 1.5
    normal.paragraph_format.space_after = Pt(0)
    for hname in ("Heading 1", "Heading 2"):
        st = doc.styles[hname]
        st.font.name = FONT
        st.font.color.rgb = RGBColor(0, 0, 0)
        st.font.bold = True

    # 标题页 / 版权页 / 题献页
    add_title_page(doc, title, author)
    cp_blocks = page_blocks(src[6])
    if cp_blocks:
        add_copyright(doc, cp_blocks)
    ded_blocks = page_blocks(src[9])
    if ded_blocks:
        add_dedication(doc, ded_blocks)

    last_para = None
    last_was_body = False
    heading_count = 0
    body_count = 0

    for pn in range(first_page - 1, min(last_page, src.page_count)):
        blocks = page_blocks(src[pn])
        if not blocks:
            continue
        j = 0
        page_starts_chapter = blocks[0]["max_size"] >= 24.0
        if page_starts_chapter:
            add_heading(doc, blocks[0], 1)
            heading_count += 1
            j = 1
            sub_blocks = []
            while j < len(blocks) and blocks[j]["max_size"] >= 19.0:
                sub_blocks.append(blocks[j])
                j += 1
            if sub_blocks:
                # 同一章节的多行副标题合并成一个 Heading 2 段落（行间用换行）
                merged = {"lines": [l for sb in sub_blocks for l in sb["lines"]]}
                add_heading(doc, merged, 2)
                heading_count += 1
            last_was_body = False
            last_para = None
        for bi in range(j, len(blocks)):
            b = blocks[bi]
            runs = block_to_runs(b)
            if not runs_text(runs).strip():
                continue
            is_first_of_page = (bi == j)
            # 跨页续段：上一页末尾是正文，本页第一个正文块没有首行缩进
            if last_was_body and last_para is not None and is_first_of_page and (not b["indented"]):
                append_continuation(last_para, runs)
                continue
            last_para = add_body(doc, runs, indent=b["indented"])
            last_was_body = True
            body_count += 1

    doc.core_properties.title = title
    doc.core_properties.author = author
    doc.core_properties.language = "en-US"
    doc.save(docx_path)
    print("OK", docx_path, "paragraphs:", len(doc.paragraphs), "headings:", heading_count, "body:", body_count)


if __name__ == "__main__":
    if len(sys.argv) < 3:
        print(__doc__)
        sys.exit(1)
    pdf, out = sys.argv[1], sys.argv[2]
    t = sys.argv[3] if len(sys.argv) > 3 else None
    a = sys.argv[4] if len(sys.argv) > 4 else None
    convert(pdf, out, t, a)