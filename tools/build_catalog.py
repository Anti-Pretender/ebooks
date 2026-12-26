# -*- coding: utf-8 -*-
"""扫描 E-books 目录，生成 README.md（分类目录表）和 catalog.json（供检索）。"""
import json, os, re, sys, urllib.parse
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
            if rel not in META:
                print("UNKNOWN FILE (no metadata):", rel)
                continue
            title, author, category, lang = META[rel]
            ext = os.path.splitext(fn)[1].lstrip(".").lower()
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
            formats.append(f)
        e = {
            "title": title, "author": author, "category": category, "lang": primary["lang"],
            "format": primary["format"], "size_mb": round(sum(x["size_mb"] for x in items), 2),
            "path": primary["path"], "url": primary["url"], "read_url": primary["read_url"],
            "formats": formats,
        }
        if "pages" in primary:
            e["pages"] = primary["pages"]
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
    lines.append(f"**在线阅读（推荐，手机直接翻页）**：{SITE} —— 支持搜索、分类筛选与封面墙，PDF / Word 均可直接站内阅读；多格式书在阅读按钮右侧下拉切换。\n")
    lines.append("**夜间模式**：书架右上角可切换日间 / 夜间。\n")
    lines.append("**找书**：把书名、作者或关键词发给豆包（例如「帮我找一下百年孤独」），会直接返回对应链接。\n")
    lines.append("---\n")

    for cat in CATEGORY_ORDER:
        items = [e for e in entries if e["category"] == cat]
        if not items:
            continue
        lines.append(f"## {cat}（{len(items)}）\n")
        lines.append("| 书名 | 作者 | 语言 | 格式 | 大小 | 阅读 |")
        lines.append("|---|---|---|---|---|---|")
        for e in items:
            link = f"[阅读]({e['read_url']})"
            fmts = " / ".join(f["format"].upper() for f in e.get("formats", [])) or e["format"].upper()
            lines.append(f"| {e['title']} | {e['author']} | {e['lang']} | {fmts} | {e['size_mb']} MB | {link} |")
        lines.append("")

    lines.append("---\n")
    lines.append("## 说明\n")
    lines.append("- 目录结构：`Fictions/`（虚构）、`Non-fictions/`（非虚构，含 `Philosophy/` 子目录）、`Español/`（西语）、根目录为考试资料。")
    lines.append("- 两本超过 GitHub 100MB 单文件上限的大部头（*Campbell Biology*、*Geosystems*）仅保存在本地电脑，未入库。")
    lines.append("- 机器可读目录见 [`catalog.json`](catalog.json)。")
    lines.append(f"- 最近更新：{date.today().isoformat()}")
    with open(os.path.join(ROOT, "README.md"), "w", encoding="utf-8", newline="\n") as f:
        f.write("\n".join(lines) + "\n")

    print(f"OK entries={len(entries)} total={total_mb:.1f}MB")

if __name__ == "__main__":
    main()