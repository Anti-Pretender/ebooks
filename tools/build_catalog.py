# -*- coding: utf-8 -*-
"""扫描 E-books 目录，生成 README.md（分类目录表）和 catalog.json（供检索）。"""
import json, os, re, sys, urllib.parse, zipfile
import xml.etree.ElementTree as ET
from datetime import date

ROOT = r"C:\Users\11445\Desktop\E-books"
OWNER = "Anti-Pretender"
REPO = "ebooks"
BRANCH = "main"
SITE = "https://anti-pretender.github.io/ebooks/"

# 手工整理的元数据：key = 相对路径（正斜杠）
META = {
    "2022年广东省深圳市中考语文真题（空白卷）.pdf": ("2022年深圳市中考语文真题（空白卷）", "—", "考试资料", "中文"),
    "sat-practice-test-1-digital.pdf": ("SAT Practice Test 1（Digital）", "College Board", "考试资料", "英文"),
    "sat-practice-test-1-answers-digital.pdf": ("SAT Practice Test 1 答案与解析（Digital）", "College Board", "考试资料", "英文"),

    "Español/Cien anos de soledad(v.3) - Gabriel Garcia Marquez (1).pdf": ("百年孤独（西语原版）", "Gabriel García Márquez", "西语书籍", "西语"),
    "Español/El Mundo de Sofía.pdf": ("苏菲的世界（西语版）", "Jostein Gaarder", "西语书籍", "西语"),
    "Español/el_llano_en_llamas-juan_rulfo.pdf": ("燃烧的原野", "Juan Rulfo", "西语书籍", "西语"),
    "Español/La casa en Mango Street _ the H - Sandra Cisneros.pdf": ("芒果街上的小屋（西语版）", "Sandra Cisneros", "西语书籍", "西语"),
    "Español/Las edades de Lulú.pdf": ("露露的年龄", "Almudena Grandes", "西语书籍", "西语"),
    "Español/One Hundred Years of Solitude - Gabriel Garcia Marquez.pdf": ("百年孤独（英文版）", "Gabriel García Márquez", "西语书籍", "英文"),
    "Español/Reina-Roja-Juan-GomezJurado.pdf": ("红皇后", "Juan Gómez-Jurado", "西语书籍", "西语"),

    "Fictions/A Space Odyssey.pdf": ("2001：太空漫游", "Arthur C. Clarke", "虚构 Fiction", "英文"),
    "Fictions/And Then There Were None - Agatha Christie.pdf": ("无人生还", "Agatha Christie", "虚构 Fiction", "英文"),
    "Fictions/Bambi A Life in the Woods (Felix Salten) (z-library.sk, 1lib.sk, z-lib.sk).pdf": ("小鹿斑比", "Felix Salten", "虚构 Fiction", "英文"),
    "Fictions/Funny Story - Emily Henry.pdf": ("Funny Story", "Emily Henry", "虚构 Fiction", "英文"),
    "Fictions/Funny Story - Emily Henry.docx": ("Funny Story（Word 可编辑版）", "Emily Henry", "虚构 Fiction", "英文"),
    "Fictions/jack-kerouac-on-the-road.pdf": ("在路上", "Jack Kerouac", "虚构 Fiction", "英文"),
    "Fictions/Jeannette_Walls_The_Glass_Castle.pdf": ("玻璃城堡", "Jeannette Walls", "虚构 Fiction", "英文"),
    "Fictions/Lady Chatterley's Lover - David Herbert Lawrence.pdf": ("查泰莱夫人的情人", "D. H. Lawrence", "虚构 Fiction", "英文"),
    "Fictions/Oblomov (Ivan Goncharov) (z-library.sk, 1lib.sk, z-lib.sk).pdf": ("奥勃洛莫夫", "Ivan Goncharov", "虚构 Fiction", "英文"),
    "Fictions/Oblomov (Ivan Goncharov) (z-library.sk, 1lib.sk, z-lib.sk).docx": ("奥勃洛莫夫（Word 可编辑版）", "Ivan Goncharov", "虚构 Fiction", "英文"),
    "Fictions/slaughterhouse-five.pdf": ("五号屠场", "Kurt Vonnegut", "虚构 Fiction", "英文"),
    "Fictions/sophies world full text.pdf": ("苏菲的世界（英文版）", "Jostein Gaarder", "虚构 Fiction", "英文"),
    "Fictions/The Grapes of Wrath (John Steinbeck) (z-library.sk, 1lib.sk, z-lib.sk).pdf": ("愤怒的葡萄", "John Steinbeck", "虚构 Fiction", "英文"),
    "Fictions/The Hitchhikers Guide to the Galaxy (Douglas Adams) (z-library.sk, 1lib.sk, z-lib.sk).pdf": ("银河系漫游指南", "Douglas Adams", "虚构 Fiction", "英文"),
    "Fictions/The sorrows of young Werther (Goethe, Johann Wolfgang von, 1749-1832) (z-library.sk, 1lib.sk, z-lib.sk).pdf": ("少年维特的烦恼", "J. W. von Goethe", "虚构 Fiction", "英文"),
    "Fictions/The Stranger.pdf": ("局外人", "Albert Camus", "虚构 Fiction", "英文"),

    "Non-fictions/第四节虚词综合_讲义.docx": ("文言虚词综合讲义（第四节）", "—", "非虚构 Non-fiction", "中文"),
    "Non-fictions/A Mathematicians Lament.pdf": ("一个数学家的叹息", "Paul Lockhart", "非虚构 Non-fiction", "英文"),
    "Non-fictions/DESA-World-Social-Report_2024_FINAL_WEB.pdf": ("World Social Report 2024", "United Nations DESA", "非虚构 Non-fiction", "英文"),
    "Non-fictions/Poor Economics (Abhijit V. Banerjee  Esther Duflo) (z-library.sk, 1lib.sk, z-lib.sk).pdf": ("贫穷的本质", "Abhijit V. Banerjee & Esther Duflo", "非虚构 Non-fiction", "英文"),
    "Non-fictions/The Penguin History of the World (6th edition) (J. M. Roberts, Odd Arne Westad) (z-library.sk, 1lib.sk, z-lib.sk).epub": ("企鹅世界史（第6版）", "J. M. Roberts & Odd Arne Westad", "非虚构 Non-fiction", "英文"),
    "Non-fictions/the-study-of-language-george-yule.pdf": ("语言研究（The Study of Language）", "George Yule", "非虚构 Non-fiction", "英文"),

    "Non-fictions/Philosophy/nigel-warburton-a-little-history-of-philosophy-yale-university-press-2011.pdf": ("哲学小史", "Nigel Warburton", "哲学 Philosophy", "英文"),
    "Non-fictions/Philosophy/Philosophical Investigations (Wittgenstein, LudwigAnscombe etc.) (z-library.sk, 1lib.sk, z-lib.sk).pdf": ("哲学研究", "Ludwig Wittgenstein", "哲学 Philosophy", "英文"),
    "Non-fictions/Philosophy/Tractatus Logico-Philosophicus.pdf": ("逻辑哲学论", "Ludwig Wittgenstein", "哲学 Philosophy", "英文"),
    "Non-fictions/Philosophy/Word and Object (Willard Van Orman Quine) (z-library.sk, 1lib.sk, z-lib.sk).pdf": ("语词和对象", "Willard Van Orman Quine", "哲学 Philosophy", "英文"),
}

CATEGORY_ORDER = ["虚构 Fiction", "非虚构 Non-fiction", "哲学 Philosophy", "西语书籍", "考试资料"]

# 作者国籍、首次出版时间、英文书名（键为合并格式后的中文主书名）
BOOK_INFO = {
    "2001：太空漫游": dict(title_en="2001: A Space Odyssey", nationality="英国", nationality_en="British", published="1968", published_en="1968"),
    "Funny Story": dict(title_en="Funny Story", nationality="美国", nationality_en="American", published="2024", published_en="2024"),
    "五号屠场": dict(title_en="Slaughterhouse-Five", nationality="美国", nationality_en="American", published="1969", published_en="1969"),
    "在路上": dict(title_en="On the Road", nationality="美国", nationality_en="American", published="1957", published_en="1957"),
    "奥勃洛莫夫": dict(title_en="Oblomov", nationality="俄罗斯", nationality_en="Russian", published="1859", published_en="1859"),
    "小鹿斑比": dict(title_en="Bambi, a Life in the Woods", nationality="奥地利", nationality_en="Austrian", published="1923", published_en="1923"),
    "少年维特的烦恼": dict(title_en="The Sorrows of Young Werther", nationality="德国", nationality_en="German", published="1774", published_en="1774"),
    "局外人": dict(title_en="The Stranger", nationality="法国", nationality_en="French", published="1942", published_en="1942"),
    "愤怒的葡萄": dict(title_en="The Grapes of Wrath", nationality="美国", nationality_en="American", published="1939", published_en="1939"),
    "无人生还": dict(title_en="And Then There Were None", nationality="英国", nationality_en="British", published="1939", published_en="1939"),
    "查泰莱夫人的情人": dict(title_en="Lady Chatterley's Lover", nationality="英国", nationality_en="British", published="1928", published_en="1928"),
    "玻璃城堡": dict(title_en="The Glass Castle", nationality="美国", nationality_en="American", published="2005", published_en="2005"),
    "苏菲的世界（英文版）": dict(title_en="Sophie's World", nationality="挪威", nationality_en="Norwegian", published="1991（英文版 1994）", published_en="1991 (English ed. 1994)"),
    "银河系漫游指南": dict(title_en="The Hitchhiker's Guide to the Galaxy", nationality="英国", nationality_en="British", published="1979", published_en="1979"),
    "World Social Report 2024": dict(title_en="World Social Report 2024", nationality="国际组织", nationality_en="International organization", published="2024", published_en="2024"),
    "一个数学家的叹息": dict(title_en="A Mathematician's Lament", nationality="美国", nationality_en="American", published="2009", published_en="2009"),
    "企鹅世界史（第6版）": dict(title_en="The Penguin History of the World (6th ed.)", nationality="英国 / 挪威", nationality_en="British / Norwegian", published="1976（第6版 2013）", published_en="1976 (6th ed. 2013)"),
    "文言虚词综合讲义（第四节）": dict(title_en="Classical Chinese Function Words: Lecture 4", nationality="—", nationality_en="—", published="—", published_en="—"),
    "语言研究（The Study of Language）": dict(title_en="The Study of Language", nationality="英国", nationality_en="British", published="1985（第4版 2010）", published_en="1985 (4th ed. 2010)"),
    "贫穷的本质": dict(title_en="Poor Economics", nationality="印度 / 法国、美国", nationality_en="Indian / French-American", published="2011（2025 增订版）", published_en="2011 (2025 ed.)"),
    "哲学小史": dict(title_en="A Little History of Philosophy", nationality="英国", nationality_en="British", published="2011", published_en="2011"),
    "哲学研究": dict(title_en="Philosophical Investigations", nationality="奥地利 / 英国", nationality_en="Austrian-British", published="1953", published_en="1953"),
    "语词和对象": dict(title_en="Word and Object", nationality="美国", nationality_en="American", published="1960", published_en="1960"),
    "逻辑哲学论": dict(title_en="Tractatus Logico-Philosophicus", nationality="奥地利 / 英国", nationality_en="Austrian-British", published="1921", published_en="1921"),
    "燃烧的原野": dict(title_en="El llano en llamas", nationality="墨西哥", nationality_en="Mexican", published="1953", published_en="1953"),
    "百年孤独（英文版）": dict(title_en="One Hundred Years of Solitude", nationality="哥伦比亚", nationality_en="Colombian", published="1967", published_en="1967"),
    "百年孤独（西语原版）": dict(title_en="Cien años de soledad", nationality="哥伦比亚", nationality_en="Colombian", published="1967", published_en="1967"),
    "红皇后": dict(title_en="Reina Roja", nationality="西班牙", nationality_en="Spanish", published="2018", published_en="2018"),
    "芒果街上的小屋（西语版）": dict(title_en="The House on Mango Street", nationality="美国", nationality_en="American", published="1984", published_en="1984"),
    "苏菲的世界（西语版）": dict(title_en="El mundo de Sofía", nationality="挪威", nationality_en="Norwegian", published="1991", published_en="1991"),
    "露露的年龄": dict(title_en="Las edades de Lulú", nationality="西班牙", nationality_en="Spanish", published="1989", published_en="1989"),
    "2022年深圳市中考语文真题（空白卷）": dict(title_en="2022 Shenzhen Zhongkao Chinese Exam (Blank)", nationality="中国", nationality_en="Chinese", published="2022", published_en="2022"),
    "SAT Practice Test 1 答案与解析（Digital）": dict(title_en="SAT Practice Test 1 Answer Explanations (Digital)", nationality="美国", nationality_en="American", published="2022", published_en="2022"),
    "SAT Practice Test 1（Digital）": dict(title_en="SAT Practice Test 1 (Digital)", nationality="美国", nationality_en="American", published="2022", published_en="2022"),
}

# Goodreads 评分与评分数（2026-12 通过 Goodreads 自动补全接口查询，取对应作品的主流版本）；
# 自编讲义、考试真题、联合国报告等没有 Goodreads 条目的书不列。
GOODREADS = {
    "2001：太空漫游": (4.18, 346680),
    "Funny Story": (4.17, 1484909),
    "五号屠场": (4.10, 1544617),
    "在路上": (3.61, 464591),
    "奥勃洛莫夫": (4.15, 45303),
    "小鹿斑比": (4.12, 38879),
    "少年维特的烦恼": (3.70, 167271),
    "局外人": (4.03, 1576749),
    "愤怒的葡萄": (4.04, 1042040),
    "无人生还": (4.26, 1752128),
    "查泰莱夫人的情人": (3.50, 144181),
    "玻璃城堡": (4.33, 1427192),
    "苏菲的世界（英文版）": (3.97, 295639),
    "银河系漫游指南": (4.22, 2098305),
    "一个数学家的叹息": (4.21, 3652),
    "企鹅世界史（第6版）": (4.08, 2621),
    "语言研究（The Study of Language）": (4.01, 2372),
    "贫穷的本质": (4.27, 25433),
    "哲学小史": (4.12, 17154),
    "哲学研究": (4.26, 16361),
    "语词和对象": (4.00, 1766),
    "逻辑哲学论": (4.10, 23512),
    "燃烧的原野": (4.20, 28757),
    "百年孤独（英文版）": (4.12, 1170046),
    "百年孤独（西语原版）": (4.12, 1170046),
    "红皇后": (4.08, 81507),
    "芒果街上的小屋（西语版）": (3.67, 257974),
    "苏菲的世界（西语版）": (3.97, 295639),
    "露露的年龄": (3.17, 9779),
}

CJK_RE = re.compile(r"[\u3400-\u4dbf\u4e00-\u9fff\uf900-\ufaff]")
LATIN_WORD_RE = re.compile(r"[A-Za-zÀ-ÖØ-öø-ÿ]+(?:['’\-][A-Za-zÀ-ÖØ-öø-ÿ]+)*")


def _docx_text(path):
    with zipfile.ZipFile(path) as z:
        root = ET.fromstring(z.read("word/document.xml"))
    ns = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
    return "\n".join("".join(t.text or "" for t in p.iter(ns + "t")) for p in root.iter(ns + "p"))


def _epub_text(path):
    out = []
    with zipfile.ZipFile(path) as z:
        for name in z.namelist():
            if name.lower().endswith((".xhtml", ".html", ".htm", ".xml")):
                raw = z.read(name).decode("utf-8", "ignore")
                raw = re.sub(r"(?is)<(script|style).*?</\1>", " ", raw)
                raw = re.sub(r"(?s)<[^>]+>", " ", raw)
                out.append(raw)
    return "\n".join(out)


def count_words(path, ext, lang):
    """返回 (数量, 单位)：中文按汉字+英文词计“字数”，英文/西语按词计。"""
    if ext == "pdf":
        import fitz  # PyMuPDF
        doc = fitz.open(path)
        text = "\n".join((p.get_text("text") or "") for p in doc)
        doc.close()
    elif ext == "docx":
        text = _docx_text(path)
    elif ext == "epub":
        text = _epub_text(path)
    else:
        return None, None
    cjk = len(CJK_RE.findall(text))
    latin = len(LATIN_WORD_RE.findall(text))
    if lang == "中文" or cjk > latin:
        return cjk + latin, "chars"
    return latin, "words"

def enc(path):
    return "/".join(urllib.parse.quote(seg) for seg in path.split("/"))

def main():
    entries = []
    for dirpath, dirnames, filenames in os.walk(ROOT):
        dirnames[:] = [d for d in dirnames if d != ".git"]
        for fn in filenames:
            if fn in (".gitignore", "README.md", "catalog.json"):
                continue
            full = os.path.join(dirpath, fn)
            rel = os.path.relpath(full, ROOT).replace("\\", "/")
            if rel in ("书架.html",) or rel.startswith(("assets/", "tools/", ".")):
                continue
            if os.path.splitext(fn)[1].lower() not in (".pdf", ".epub", ".docx", ".mobi", ".azw3", ".txt"):
                continue
            size_mb = os.path.getsize(full) / (1024 * 1024)
            if size_mb >= 100:
                continue  # 超限大文件不入库、不列入目录
            ext = os.path.splitext(fn)[1].lstrip(".").lower()
            if rel not in META and ext == "docx":
                stem = rel[:-5]
                for sib in (stem + ".pdf", stem + ".epub"):
                    if sib in META:
                        st, sa, sc, sl = META[sib]
                        META[rel] = (st + "（Word 可编辑版）", sa, sc, sl)
                        break
            if rel not in META:
                print("UNKNOWN FILE (no metadata):", rel)
                continue
            title, author, category, lang = META[rel]
            url = f"https://github.com/{OWNER}/{REPO}/blob/{BRANCH}/{enc(rel)}"
            read_url = (SITE + "#" + urllib.parse.quote(rel, safe="/")) if ext in ("pdf", "docx") else url
            entries.append({
                "title": title, "author": author, "category": category, "lang": lang,
                "format": ext, "size_mb": round(size_mb, 2), "path": rel, "url": url,
                "read_url": read_url,
            })

    missing = set(META) - {e["path"] for e in entries}
    if missing:
        print("MISSING FILES LISTED IN META:")
        for m in sorted(missing):
            print("  ", m)

    # 给 PDF 补上总页数（用于阅读进度条）；未装 pypdf 则跳过
    try:
        from pypdf import PdfReader
        for e in entries:
            if e["format"] == "pdf" and "pages" not in e:
                try:
                    e["pages"] = len(PdfReader(os.path.join(ROOT, e["path"])).pages)
                except Exception as ex:
                    print("PAGES FAIL", e["path"], ex)
    except ImportError:
        print("pypdf not installed; skip page counts")

    # 统计每本书的篇幅（PDF / Word / EPUB）
    for e in entries:
        try:
            wc, unit = count_words(os.path.join(ROOT, e["path"]), e["format"], e["lang"])
            if wc is not None:
                e["words"], e["word_unit"] = wc, unit
        except Exception as ex:
            print("WORDS FAIL", e["path"], ex)

    # 同名的 PDF / Word 等格式合并成一张书目卡片，formats 里放各格式信息
    def base_title(t):
        return re.sub(r"（Word 可编辑版）$", "", t)

    groups = {}
    for e in entries:
        key = (base_title(e["title"]), e["author"], e["category"])
        groups.setdefault(key, []).append(e)

    fmt_order = {"pdf": 0, "docx": 1, "epub": 2, "mobi": 3, "azw3": 4, "txt": 5}
    entries = []
    for (title, author, category), items in groups.items():
        items.sort(key=lambda x: (fmt_order.get(x["format"], 9), x["path"]))
        primaries = [x for x in items if x["format"] == "pdf"] or \
                    [x for x in items if x["title"] == title] or items
        primary = primaries[0]
        formats = []
        for x in items:
            f = {k: x[k] for k in ("format", "path", "url", "read_url", "size_mb", "title")}
            if "pages" in x:
                f["pages"] = x["pages"]
            if "words" in x:
                f["words"], f["word_unit"] = x["words"], x["word_unit"]
            formats.append(f)
        info = BOOK_INFO.get(title, {})
        if not info:
            print("NO INFO:", title)
        e = {
            "title": title, "title_en": info.get("title_en", title),
            "author": author, "nationality": info.get("nationality", "—"),
            "nationality_en": info.get("nationality_en", info.get("nationality", "—")),
            "published": info.get("published", "—"),
            "published_en": info.get("published_en", info.get("published", "—")),
            "category": category, "lang": primary["lang"],
            "format": primary["format"], "size_mb": round(sum(x["size_mb"] for x in items), 2),
            "path": primary["path"], "url": primary["url"], "read_url": primary["read_url"],
            "formats": formats,
        }
        if "pages" in primary:
            e["pages"] = primary["pages"]
        if "words" in primary:
            e["words"], e["word_unit"] = primary["words"], primary["word_unit"]
        if title in GOODREADS:
            e["rating"], e["ratings_count"] = GOODREADS[title]
        entries.append(e)

    # 给条目挂上封面（由 tools/build_covers.py 生成的 covers/manifest.json）
    covers_path = os.path.join(ROOT, "covers", "manifest.json")
    covers = {}
    if os.path.exists(covers_path):
        with open(covers_path, encoding="utf-8") as f:
            covers = json.load(f)
    for e in entries:
        cov = next((covers[f["path"]] for f in e["formats"] if f["path"] in covers), None)
        if cov:
            e["cover"] = cov
        else:
            print("NO COVER:", e["path"])

    order = {c: i for i, c in enumerate(CATEGORY_ORDER)}
    entries.sort(key=lambda e: (order.get(e["category"], 99), e["title"]))

    with open(os.path.join(ROOT, "catalog.json"), "w", encoding="utf-8") as f:
        json.dump(entries, f, ensure_ascii=False, indent=2)

    # README
    total_mb = sum(e["size_mb"] for e in entries)
    lines = []
    lines.append("# 📚 Henry 的电子书库\n")
    lines.append(f"> {len(entries)} 本 · {total_mb:.1f} MB · 公开仓库，任何人免登录可看\n")
    lines.append(f"**在线阅读（推荐，手机直接翻页）**：{SITE} —— 支持搜索、分类筛选与封面墙，PDF / Word 均可直接站内阅读（每本书均提供 Word 可编辑版）；多格式书在阅读按钮右侧下拉切换。\n")
    lines.append("**夜间模式**：书架右上角可切换日间 / 夜间；旁边的语言按钮可切换中文 / English。\n")
    lines.append("**排序**：搜索框下方右侧可按篇幅（字数）、首次出版年份、书名 A–Z、Goodreads 评分排序，支持升降序切换并记住选择。\n")
    lines.append("**找书**：把书名、作者或关键词发给豆包（例如「帮我找一下百年孤独」），会直接返回对应链接。\n")
    lines.append("---\n")

    for cat in CATEGORY_ORDER:
        items = [e for e in entries if e["category"] == cat]
        if not items:
            continue
        lines.append(f"## {cat}（{len(items)}）\n")
        lines.append("| 书名 | 作者 | 国籍 | 语言 | 格式 | 字数 | 首次出版 | Goodreads | 大小 | 阅读 |")
        lines.append("|---|---|---|---|---|---|---|---|---|---|")
        for e in items:
            link = f"[阅读]({e['read_url']})"
            fmts = " / ".join(f["format"].upper() for f in e.get("formats", [])) or e["format"].upper()
            if e.get("words"):
                wtxt = f"{e['words']:,} 字" if e.get("word_unit") == "chars" else f"约 {e['words']/10000:.1f} 万词"
            else:
                wtxt = "—"
            rating = f"★ {e['rating']:.2f}" if e.get("rating") else "—"
            lines.append(f"| {e['title']} | {e['author']} | {e['nationality']} | {e['lang']} | {fmts} | {wtxt} | {e['published']} | {rating} | {e['size_mb']} MB | {link} |")
        lines.append("")

    lines.append("---\n")
    lines.append("## 说明\n")
    lines.append("- 目录结构：`Fictions/`（虚构）、`Non-fictions/`（非虚构，含 `Philosophy/` 子目录）、`Español/`（西语）、根目录为考试资料。")
    lines.append("- 两本超过 GitHub 100MB 单文件上限的大部头（*Campbell Biology*、*Geosystems*）仅保存在本地电脑，未入库。")
    lines.append("- 书目信息含作者国籍、首次出版时间与篇幅（英文 / 西语按词数，中文按字数）；书架右上角可切换中英文界面。")
    lines.append("- 每本书均提供 Word 可编辑版（纯文字重排，方便站内划词与复制）；原 PDF 中的插图、表格、公式等版式不保留，需要看图或原版排版时在阅读按钮右侧下拉切回 PDF。")
    lines.append("- 机器可读目录见 [`catalog.json`](catalog.json)。")
    lines.append(f"- 最近更新：{date.today().isoformat()}")
    with open(os.path.join(ROOT, "README.md"), "w", encoding="utf-8", newline="\n") as f:
        f.write("\n".join(lines) + "\n")

    print(f"OK entries={len(entries)} total={total_mb:.1f}MB")

if __name__ == "__main__":
    main()