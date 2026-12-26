# -*- coding: utf-8 -*-
"""为书库生成封面图 covers/<slug>.jpg 并写 covers/manifest.json。

来源优先级：
1. covers/manual.json 里手工指定的封面文件（网上下载的标准封面 / 自制封面）
2. PDF 第 1 页自带整页封面图 -> 直接抽取原图
3. EPUB 内嵌 cover-image
4. 与同名文件共用（如 PDF 与 Word 版的 Funny Story）
缺封面的书会在输出里列出。
"""
import hashlib
import io
import json
import os
import re
import sys
import zipfile

import pymupdf
from PIL import Image

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
COVER_DIR = os.path.join(ROOT, "covers")
MANIFEST = os.path.join(COVER_DIR, "manifest.json")
MANUAL = os.path.join(COVER_DIR, "manual.json")
MAX_W = 520


def slug_for(path):
    base = os.path.splitext(os.path.basename(path))[0]
    ascii_base = re.sub(r"[^A-Za-z0-9]+", "-", base).strip("-").lower()
    h = hashlib.md5(base.encode("utf-8")).hexdigest()[:8]
    if len(ascii_base) >= 3:
        return (ascii_base[:48] + "-" + h).strip("-")
    return "book-" + h


def save_image(img, target):
    img = img.convert("RGB")
    w, h = img.size
    if w > MAX_W:
        img = img.resize((MAX_W, max(1, round(h * MAX_W / w))), Image.LANCZOS)
    img.save(target, "JPEG", quality=84, optimize=True)


def extract_pdf_cover(pdf_path):
    doc = pymupdf.open(pdf_path)
    if doc.page_count == 0:
        return None
    page = doc[0]
    page_area = page.rect.width * page.rect.height
    best = None
    for im in page.get_images(full=True):
        xref = im[0]
        try:
            rects = page.get_image_rects(xref)
        except Exception:
            rects = []
        if not rects:
            continue
        area = max(r.width * r.height for r in rects) / page_area
        if area >= 0.75 and (best is None or area > best[0]):
            best = (area, xref)
    if best is None:
        return None
    xref = best[1]
    try:
        pix = pymupdf.Pixmap(doc, xref)
        if pix.n - pix.alpha > 3:
            pix = pymupdf.Pixmap(pymupdf.csRGB, pix)
        img = Image.open(io.BytesIO(pix.tobytes("png")))
        return img
    except Exception:
        return None


def extract_epub_cover(epub_path):
    try:
        z = zipfile.ZipFile(epub_path)
        names = z.namelist()
        container = z.read("META-INF/container.xml").decode("utf-8", "ignore")
        m = re.search(r'full-path="([^"]+)"', container)
        if not m:
            return None
        opf_path = m.group(1)
        opf = z.read(opf_path).decode("utf-8", "ignore")
        base = os.path.dirname(opf_path)
        cover_href = None
        m = re.search(r'<item[^>]+properties="[^"]*cover-image[^"]*"[^>]*href="([^"]+)"', opf)
        if m:
            cover_href = m.group(1)
        if not cover_href:
            m = re.search(r'<item[^>]+href="([^"]+)"[^>]*properties="[^"]*cover-image[^"]*"', opf)
            if m:
                cover_href = m.group(1)
        if not cover_href:
            m = re.search(r'<meta[^>]+name="cover"[^>]+content="([^"]+)"', opf)
            if m:
                cid = m.group(1)
                m2 = re.search(r'<item[^>]+id="' + re.escape(cid) + r'"[^>]+href="([^"]+)"', opf)
                if m2:
                    cover_href = m2.group(1)
        if not cover_href:
            imgs = [n for n in names if n.lower().endswith((".jpg", ".jpeg", ".png"))]
            cover_href = imgs[0] if imgs else None
        if not cover_href:
            return None
        cand = os.path.normpath(os.path.join(base, cover_href)).replace("\\", "/")
        if cand not in names:
            cand = next((n for n in names if n.endswith(os.path.basename(cover_href))), None)
        if not cand:
            return None
        return Image.open(io.BytesIO(z.read(cand)))
    except Exception:
        return None


def main():
    os.makedirs(COVER_DIR, exist_ok=True)
    with open(os.path.join(ROOT, "catalog.json"), encoding="utf-8") as f:
        cat = json.load(f)
    manual = {}
    if os.path.exists(MANUAL):
        manual = json.load(open(MANUAL, encoding="utf-8"))
    manifest_path = {}
    if os.path.exists(MANIFEST):
        try:
            manifest_path = json.load(open(MANIFEST, encoding="utf-8"))
        except Exception:
            manifest_path = {}

    missing = []
    for e in cat:
        path = e["path"]
        base = os.path.splitext(os.path.basename(path))[0]
        slug = slug_for(path)
        target = os.path.join(COVER_DIR, slug + ".jpg")
        rel = "covers/" + slug + ".jpg"
        # 1. 手工指定
        if path in manual:
            mf = os.path.join(COVER_DIR, manual[path])
            if os.path.exists(mf):
                manifest_path[path] = "covers/" + manual[path]
                continue
        # 2. 已生成过（含共用封面）
        if path in manifest_path and os.path.exists(os.path.join(ROOT, manifest_path[path])):
            continue
        if os.path.exists(target):
            manifest_path[path] = rel
            continue
        img = None
        if e["format"] == "pdf":
            img = extract_pdf_cover(os.path.join(ROOT, path))
        elif e["format"] == "epub":
            img = extract_epub_cover(os.path.join(ROOT, path))
        if img is not None:
            save_image(img, target)
            manifest_path[path] = rel
        else:
            missing.append((path, slug))

    # 同名文件共用封面（如 docx 用同名 pdf 的封面）
    by_base = {}
    for path, cover in manifest_path.items():
        by_base.setdefault(os.path.splitext(os.path.basename(path))[0], cover)
    still = []
    for path, slug in missing:
        base = os.path.splitext(os.path.basename(path))[0]
        if base in by_base:
            manifest_path[path] = by_base[base]
        else:
            still.append((path, slug))

    # 保持与 catalog 顺序一致
    ordered = {e["path"]: manifest_path[e["path"]] for e in cat if e["path"] in manifest_path}
    with open(MANIFEST, "w", encoding="utf-8") as f:
        json.dump(ordered, f, ensure_ascii=False, indent=2)
    print("covers:", len(ordered), "/", len(cat))
    for path, slug in still:
        print("MISSING", slug, "|", path)


if __name__ == "__main__":
    main()