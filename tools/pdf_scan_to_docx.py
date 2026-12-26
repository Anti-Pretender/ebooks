# -*- coding: utf-8 -*-
"""把带 OCR 文字层的扫描 PDF 按行距重排成可编辑 Word(.docx)。

适用于文字层一行一个 block、没有明显段落标记的扫描书（如 Internet Archive 版本）。
用法:
    python tools/pdf_scan_to_docx.py input.pdf output.docx [--title T] [--author A]
        [--first-page N] [--last-page N]

特点:
- 跳过页眉、页脚页码与明显 OCR 噪点
- 按行距判断段落，跨页断句自动接回上一段
- 识别 Part / Chapter 标题，生成 Word 标题样式
"""
import argparse
import os
import re

import pymupdf
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor

FONT = "Times New Roman"
HEADING_RE = re.compile(r"^(Part|Chapter)\s+\d+$", re.I)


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


def page_lines(page):
    """返回 [(y0, y1, text)]，过滤页眉页脚和少量 OCR 噪点。"""
    lines = []
    for b in page.get_text("dict")["blocks"]:
        if b.get("type") != 0:
            continue
        for l in b.get("lines", []):
            text = "".join(sp["text"] for sp in l["spans"]).strip()
            if not text:
                continue
            y0, y1 = l["bbox"][1], l["bbox"][3]
            # 页脚页码（扫描版通常在最底部）
            if y0 > 600:
                continue
            # 顶部孤立的短小写 OCR 噪点，如 "oe" / "yee"
            if y1 < 35 and len(text) < 6 and not re.search(r"[A-Z0-9]", text):
                continue
            lines.append((y0, y1, text))
    lines.sort(key=lambda x: (x[0], x[1]))
    return lines


def clean_join(parts):
    """合并换行行：行尾连字符直接拼，其他加空格。"""
    out = ""
    for i, part in enumerate(parts):
        part = part.strip()
        if not part:
            continue
        if not out:
            out = part
        elif out.endswith("-"):
            out += part
        else:
            out += " " + part
    out = re.sub(r"\s+", " ", out).strip()
    return out


def ends_sentence(text):
    return bool(re.search(r'[.!?…"”’)\]]$', text.strip()))


def add_page_break(doc):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(0)
    p.add_run().add_break(WD_BREAK.PAGE)


def add_title_page(doc, title, author, translator):
    for _ in range(6):
        doc.add_paragraph()
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(title.upper())
    set_run_font(r, size=28, bold=True)
    for _ in range(5):
        doc.add_paragraph()
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_run_font(p.add_run("A NOVEL"), size=12)
    for _ in range(7):
        doc.add_paragraph()
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_run_font(p.add_run(author.upper()), size=17, bold=True)
    if translator:
        doc.add_paragraph()
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        set_run_font(p.add_run(translator), size=11, italic=True)
    add_page_break(doc)


def add_heading(doc, text, level):
    style = "Heading 1" if level == 1 else "Heading 2"
    p = doc.add_paragraph(style=style)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf = p.paragraph_format
    pf.space_before = Pt(30 if level == 1 else 18)
    pf.space_after = Pt(18 if level == 1 else 12)
    pf.keep_with_next = True
    pf.line_spacing = 1.15
    r = p.add_run(text)
    set_run_font(r, size=22 if level == 1 else 16, bold=True)
    r.font.color.rgb = RGBColor(0, 0, 0)
    return p


def add_body(doc, text, center=False, italic=False):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_after = Pt(0)
    pf.line_spacing = 1.5
    if center:
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        set_run_font(p.add_run(text), size=12, bold=True, italic=italic)
    else:
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        pf.first_line_indent = Inches(0.32)
        set_run_font(p.add_run(text), size=12, italic=italic)
    return p


def convert(pdf_path, docx_path, title=None, author=None,
            first_page=1, last_page=None):
    src = pymupdf.open(pdf_path)
    meta = src.metadata or {}
    title = title or meta.get("title") or os.path.splitext(os.path.basename(pdf_path))[0]
    author = author or meta.get("author") or ""
    last_page = last_page or src.page_count
    first_page = max(1, first_page)
    last_page = min(src.page_count, last_page)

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

    translator = ""
    # 若书名页里有译者信息，顺手提取；找不到就用默认值
    if src.page_count >= 7:
        front = src[6].get_text()
        m = re.search(r"Translated from the Russian by ([^\n]+)", front)
        if m:
            translator = "Translated from the Russian by " + m.group(1).strip()
    add_title_page(doc, title, author, translator)

    paragraphs = []  # 已完成段落（或标题）
    buf = []

    def flush():
        nonlocal buf
        if not buf:
            return
        text = clean_join(buf)
        buf = []
        if not text:
            return
        if HEADING_RE.match(text):
            parts = text.split()
            level = 1 if parts[0].lower() == "part" else 2
            paragraphs.append(("heading", level, text))
        elif text.upper() == "THE END":
            paragraphs.append(("end", text))
        else:
            paragraphs.append(("body", None, text))

    for pno in range(first_page - 1, last_page):
        lines = page_lines(src[pno])
        if not lines:
            continue
        prev_y0 = None
        for y0, y1, text in lines:
            # 页首的 "OBLOMOV" 页眉
            if re.fullmatch(r"OBLOMOV", text):
                prev_y0 = y0
                continue
            heading = HEADING_RE.match(text)
            if heading:
                flush()
                paragraphs.append(("heading", 1 if heading.group(1).lower() == "part" else 2, text))
                prev_y0 = y0
                continue
            # 行距约 10–13；段间行距通常 >=14，同时上一行以句末标点收尾
            if (prev_y0 is not None and (y0 - prev_y0) >= 13.2
                    and buf and ends_sentence(buf[-1])):
                flush()
            buf.append(text)
            prev_y0 = y0
        # 页末：若本页最后一行不是句末标点，跨页接续到下一页，不 flush
        if buf:
            tail = clean_join(buf)
            if ends_sentence(tail):
                flush()
            else:
                # 下一页开头若是句末大写对话/新段落，需要根据情况判断；
                # 这里先保留，下一页第一行会按行距继续拼进来
                pass
    flush()

    # 输出：跨页/段首可能遗留的标题页
    body_count = 0
    heading_count = 0
    for item in paragraphs:
        kind = item[0]
        if kind == "heading":
            add_heading(doc, item[2], item[1])
            heading_count += 1
        elif kind == "end":
            p = add_body(doc, item[1], center=True, italic=True)
            p.paragraph_format.space_before = Pt(24)
        else:
            text = item[2]
            # 跳过空段与纯 OCR 噪点
            if len(text) < 2:
                continue
            add_body(doc, text)
            body_count += 1

    doc.core_properties.title = title
    doc.core_properties.author = author
    doc.core_properties.language = "en-US"
    doc.save(docx_path)
    words = sum(len(item[2].split()) for item in paragraphs if item[0] == "body")
    print("OK", docx_path, "paragraphs:", len(doc.paragraphs),
          "headings:", heading_count, "body:", body_count, "words:", words)


def parse_args():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("pdf")
    ap.add_argument("docx")
    ap.add_argument("--title")
    ap.add_argument("--author")
    ap.add_argument("--first-page", type=int, default=1)
    ap.add_argument("--last-page", type=int)
    return ap.parse_args()


if __name__ == "__main__":
    args = parse_args()
    convert(args.pdf, args.docx, args.title, args.author,
            args.first_page, args.last_page)