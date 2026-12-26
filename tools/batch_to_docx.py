# -*- coding: utf-8 -*-
"""批量把 PDF / EPUB 转成可编辑 Word（.docx）。

用法：
    python tools/batch_to_docx.py [--only "书名关键词"] [--outdir DIR] [--overwrite]

- PDF：按行距、首行缩进和句末标点重排段落；保留纯文字，图片/表格/公式等版式不保留。
- EPUB：按 spine 顺序抽取正文段落。
"""
import argparse, json, os, re, statistics, sys, zipfile
import xml.etree.ElementTree as ET
from html.parser import HTMLParser
from collections import Counter

import pymupdf
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor

ROOT = r"C:\Users\11445\Desktop\E-books"
CJK_RE = re.compile(r"[\u3400-\u4dbf\u4e00-\u9fff\uf900-\ufaff]")
SENT_END_RE = re.compile(r'[.!?…。！？"”’)\]\u00bb]$')
PAGE_NUM_RE = re.compile(r'(?i)^(page\s*)?[0-9ivxlcdm]{1,6}$')
XML_BAD_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f\ufffe\uffff]")


def sanitize_text(s):
    return XML_BAD_RE.sub("", s or "")


def set_style_fonts(doc, font="Times New Roman", east="SimSun"):
    normal = doc.styles["Normal"]
    normal.font.name = font
    normal.font.size = Pt(12)
    rpr = normal.element.get_or_add_rPr()
    rf = rpr.find(qn("w:rFonts"))
    if rf is None:
        rf = rpr.makeelement(qn("w:rFonts"), {})
        rpr.insert(0, rf)
    for attr in ("w:ascii", "w:hAnsi", "w:cs"):
        rf.set(qn(attr), font)
    rf.set(qn("w:eastAsia"), east)
    normal.paragraph_format.line_spacing = 1.5
    normal.paragraph_format.space_after = Pt(0)
    normal.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    for hname in ("Heading 1", "Heading 2", "Title"):
        st = doc.styles[hname]
        st.font.name = font
        st.font.color.rgb = RGBColor(0, 0, 0)
        st.font.bold = True


def new_document(title, author, lang="en-US"):
    doc = Document()
    sec = doc.sections[0]
    sec.page_width = Inches(8.27)
    sec.page_height = Inches(11.69)
    for side in ("left_margin", "right_margin", "top_margin", "bottom_margin"):
        setattr(sec, side, Inches(1))
    set_style_fonts(doc)
    p = doc.add_paragraph(style="Title")
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.add_run(sanitize_text(title))
    if author and author != "—":
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(sanitize_text(author))
        r.italic = True
    doc.core_properties.title = title
    doc.core_properties.author = author if author and author != "—" else ""
    doc.core_properties.language = lang
    return doc


def ends_sentence(text):
    return bool(SENT_END_RE.search(text.strip()))


def clean_join(buf):
    out = ""
    for part in buf:
        part = part.strip()
        if not part:
            continue
        if not out:
            out = part
        elif out.endswith("-") and len(out) > 2 and out[-2].isalnum() and part[:1].islower():
            out = out[:-1] + part
        elif CJK_RE.search(out[-1:]) and CJK_RE.match(part[:1]):
            out += part
        else:
            out += " " + part
    return sanitize_text(re.sub(r"\s+", " ", out).strip())


def spans_to_text(spans):
    out = ""
    prev_x1 = None
    for s in sorted(spans, key=lambda s: s["bbox"][0]):
        t = s["text"]
        if not t:
            continue
        if out and prev_x1 is not None:
            gap = s["bbox"][0] - prev_x1
            if gap > max(0.9, 0.16 * s["size"]) and not out.endswith(" ") and not t.startswith(" "):
                out += " "
        out += t
        prev_x1 = s["bbox"][2]
    return out


def extract_pdf_pages(path):
    src = pymupdf.open(path)
    pages = []
    size_weight = Counter()
    for page in src:
        H, W = page.rect.height, page.rect.width
        plines = []
        blocks = page.get_text("dict")["blocks"]
        for bi, b in enumerate(blocks):
            if b.get("type") != 0:
                continue
            raw_lines = sorted(b.get("lines", []), key=lambda l: (l["bbox"][1], l["bbox"][0]))
            # 有些 PDF 把同一行的每个单词输出成独立 line（y 相同、x 递增）：先按 y 合并成视觉行
            merged = []
            for l in raw_lines:
                spans = [s for s in l.get("spans", []) if s.get("text")]
                text = spans_to_text(spans)
                if not text.strip():
                    continue
                x0, y0, x1, y1 = l["bbox"]
                if merged and abs(y0 - merged[-1]["y0"]) <= 2.0 and abs((y1 - y0) - (merged[-1]["y1"] - merged[-1]["y0"])) <= 3.0:
                    g = merged[-1]
                    prev = g["text"]
                    if prev and text:
                        if text[0] in ".,;:!?%)]}’”" or prev[-1] in "([{“‘":
                            g["text"] = prev + text
                        elif prev.endswith("-"):
                            g["text"] = prev + text
                        else:
                            g["text"] = prev + " " + text
                    else:
                        g["text"] = prev + text
                    g["x0"] = min(g["x0"], x0); g["x1"] = max(g["x1"], x1)
                    g["y0"] = min(g["y0"], y0); g["y1"] = max(g["y1"], y1)
                    g["_spans"].extend(spans)
                else:
                    merged.append({"x0": x0, "y0": y0, "x1": x1, "y1": y1, "text": text,
                                   "_spans": list(spans)})
            for g in merged:
                text = re.sub(r"\s+", " ", g["text"]).strip()
                if not text:
                    continue
                spans = g["_spans"]
                nonspace = [s for s in spans if s["text"].strip()]
                nchar = sum(len(s["text"].strip()) for s in nonspace) or 1
                size = sum(s["size"] * len(s["text"].strip()) for s in nonspace) / nchar
                bold = sum(1 for s in nonspace if s.get("flags", 0) & 16) >= max(1, len(nonspace) // 2)
                x0, y0, x1, y1 = g["x0"], g["y0"], g["x1"], g["y1"]
                # 跳过页眉、页脚和页码
                if (y0 > H * 0.94 or y1 < H * 0.045) and len(text) < 90:
                    continue
                if PAGE_NUM_RE.match(text) and (y0 > H * 0.88 or y1 < H * 0.1):
                    continue
                plines.append({"block": bi, "x0": x0, "y0": y0, "x1": x1, "y1": y1,
                               "size": size, "bold": bold, "text": text})
                size_weight[round(size, 1)] += len(text)
        pages.append(plines)
    src.close()
    body_size = size_weight.most_common(1)[0][0] if size_weight else 12.0
    # 典型行距：同一栏内相邻视觉行的 y0 差，取中位数（兼容逐行/逐词成块与双倍行距）
    dys = []
    for plines in pages:
        for i in range(1, len(plines)):
            a, b = plines[i - 1], plines[i]
            d = b["y0"] - a["y0"]
            if abs(b["x0"] - a["x0"]) < 60 and 0.55 * a["size"] < d < 3.4 * max(a["size"], b["size"]):
                dys.append(d)
    line_dy = statistics.median(dys) if dys else body_size * 1.3
    return pages, body_size, line_dy


def convert_pdf(pdf_path, out_path, title, author, lang="en-US"):
    pages, body_size, line_dy = extract_pdf_pages(pdf_path)
    doc = new_document(title, author, lang)
    buf = []
    prev = None
    para_count = 0
    heading_count = 0

    def flush():
        nonlocal buf, para_count
        if not buf:
            return
        text = clean_join(buf)
        buf = []
        if len(text) < 1:
            return
        doc.add_paragraph(text)
        para_count += 1

    for pi, plines in enumerate(pages):
        if not plines:
            continue
        # 跨页续段：只有上一页最后一句没收尾才把上一页缓冲带过来
        page_started = False
        for ln in plines:
            text = sanitize_text(re.sub(r"\s+", " ", ln["text"])).strip()
            is_heading = (ln["size"] > body_size * 1.25 and len(text) <= 120)
            if is_heading:
                flush()
                doc.add_paragraph(text, style="Heading 1")
                heading_count += 1
                prev = None
                continue
            if buf and prev is not None:
                dy = ln["y0"] - prev["y0"]
                # 分栏 / 换页导致的纵坐标回跳
                if dy < -max(4.0, body_size * 0.5):
                    flush()
                elif dy > line_dy * 1.45:
                    flush()
                else:
                    indent = ln["x0"] - prev["x0"]
                    if indent > max(body_size * 1.15, 14):
                        flush()
                    elif indent > max(body_size * 0.65, 7) and ends_sentence(prev["text"]):
                        flush()
                    elif dy > line_dy * 0.9 and ends_sentence(prev["text"]) and re.match(r'^[A-Z0-9\u00bf\u00a1\u4e00-\u9fff"“”‘’(\[]', text):
                        flush()
            buf.append(text)
            prev = ln
            page_started = True
        if buf and ends_sentence(buf[-1]):
            flush()
            prev = None
    flush()
    doc.save(out_path)
    return {"paragraphs": para_count, "headings": heading_count, "pages": len(pages)}


class _EPUBText(HTMLParser):
    BLOCK = {"p", "div", "li", "blockquote", "tr", "td", "th", "dd", "dt", "pre", "section", "article"}
    HEAD = {"h1", "h2", "h3", "h4", "h5", "h6"}

    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.items = []
        self.buf = []
        self.skip = 0
        self.head_level = 0

    def handle_starttag(self, tag, attrs):
        tag = tag.lower()
        if tag in ("script", "style", "head"):
            self.skip += 1
        elif tag == "br":
            self.buf.append(" ")
        elif tag in self.BLOCK or tag in self.HEAD:
            self._flush()
            if tag in self.HEAD:
                self.head_level = int(tag[1])
        elif tag == "img":
            pass

    def handle_endtag(self, tag):
        tag = tag.lower()
        if tag in ("script", "style", "head"):
            self.skip = max(0, self.skip - 1)
        elif tag in self.BLOCK or tag in self.HEAD:
            self._flush()
            if tag in self.HEAD:
                self.head_level = 0

    def handle_data(self, data):
        if not self.skip:
            self.buf.append(data)

    def _flush(self):
        text = re.sub(r"\s+", " ", "".join(self.buf)).strip()
        self.buf = []
        if text:
            self.items.append((self.head_level, text))


def convert_epub(epub_path, out_path, title, author, lang="en-US"):
    doc = new_document(title, author, lang)
    para_count = heading_count = 0
    with zipfile.ZipFile(epub_path) as z:
        names = z.namelist()
        cont = z.read("META-INF/container.xml").decode("utf-8", "ignore")
        m = re.search(r'full-path="([^"]+)"', cont)
        opf_path = m.group(1) if m else next(n for n in names if n.endswith(".opf"))
        base = os.path.dirname(opf_path)
        opf = z.read(opf_path).decode("utf-8", "ignore")
        manifest = {}
        for mm in re.finditer(r"<item\b[^>]*>", opf):
            tag = mm.group(0)
            iid = re.search(r'id="([^"]+)"', tag)
            href = re.search(r'href="([^"]+)"', tag)
            mt = re.search(r'media-type="([^"]+)"', tag)
            if iid and href:
                manifest[iid.group(1)] = (href.group(1), mt.group(1) if mt else "")
        order = []
        for mm in re.finditer(r"<itemref\b[^>]*>", opf):
            idref = re.search(r'idref="([^"]+)"', mm.group(0))
            if idref and idref.group(1) in manifest:
                href, mt = manifest[idref.group(1)]
                if "html" in mt or href.lower().endswith((".xhtml", ".html", ".htm")):
                    order.append(os.path.normpath(os.path.join(base, href)).replace("\\", "/"))
        seen = set()
        for href in order:
            if href in seen or href not in names:
                continue
            seen.add(href)
            raw = z.read(href).decode("utf-8", "ignore")
            parser = _EPUBText()
            try:
                parser.feed(raw)
                parser.close()
                parser._flush()
            except Exception:
                continue
            for level, text in parser.items:
                if len(text) < 1:
                    continue
                if level:
                    doc.add_paragraph(text, style="Heading 1" if level <= 2 else "Heading 2")
                    heading_count += 1
                else:
                    doc.add_paragraph(text)
                    para_count += 1
    doc.save(out_path)
    return {"paragraphs": para_count, "headings": heading_count}


def docx_path_for(src_path):
    base, _ = os.path.splitext(src_path)
    return base + ".docx"


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--only", default="")
    ap.add_argument("--limit", type=int, default=0)
    ap.add_argument("--overwrite", action="store_true")
    ap.add_argument("--outdir", default="")
    ap.add_argument("--catalog", default=os.path.join(ROOT, "catalog.json"))
    args = ap.parse_args()
    cat = json.load(open(args.catalog, encoding="utf-8"))
    todo = []
    for e in cat:
        fs = e.get("formats", [])
        if any(f["format"] == "docx" for f in fs):
            continue
        prim = next((f for f in fs if f["format"] in ("pdf", "epub")), None)
        if not prim:
            continue
        if args.only and args.only.lower() not in (e["title"] + " " + e.get("title_en", "")).lower():
            continue
        todo.append((e, prim))
    if args.limit:
        todo = todo[:args.limit]
    print("TODO", len(todo))
    for e, f in todo:
        src = os.path.join(ROOT, f["path"])
        out = docx_path_for(src)
        if args.outdir:
            os.makedirs(args.outdir, exist_ok=True)
            out = os.path.join(args.outdir, re.sub(r'[\\/:*?"<>|]+', '_', e["title"]) + ".docx")
        if os.path.exists(out) and not args.overwrite:
            print("SKIP existing", out)
            continue
        rel = os.path.relpath(out, ROOT).replace("\\", "/")
        lang = {"英文": "en-US", "中文": "zh-CN", "西语": "es-ES"}.get(e.get("lang"), "en-US")
        try:
            if f["format"] == "pdf":
                info = convert_pdf(src, out, e.get("title_en") or e["title"], e["author"], lang)
            else:
                info = convert_epub(src, out, e.get("title_en") or e["title"], e["author"], lang)
            mb = os.path.getsize(out) / (1024 * 1024)
            print(f"OK {e['title']} -> {rel} {mb:.2f}MB {info}", flush=True)
        except Exception as ex:
            print(f"FAIL {e['title']} {f['path']}: {ex}", flush=True)


if __name__ == "__main__":
    main()