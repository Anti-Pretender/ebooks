# -*- coding: utf-8 -*-
"""阅读台账管理：reading-log.json
用法：
  python tools/reading_log.py status
  python tools/reading_log.py add 12                 # 今天读了 12 页（当前在读的书）
  python tools/reading_log.py add 12 --date 2026-12-26 --book oblomov
  python tools/reading_log.py set-page 30            # 直接报告读到了第 30 页
"""
import json, os, sys, argparse, math
from datetime import datetime, timedelta, timezone
from urllib.parse import urlsplit, urlunsplit, parse_qsl, urlencode

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
LOG_PATH = os.path.join(ROOT, "reading-log.json")
TZ = timezone(timedelta(hours=8))
SITE = "https://anti-pretender.github.io/ebooks/"


def now():
    return datetime.now(TZ)


def load():
    with open(LOG_PATH, "r", encoding="utf-8") as f:
        return json.load(f)


def save(data):
    data["updated_at"] = now().strftime("%Y-%m-%dT%H:%M:%S+08:00")
    with open(LOG_PATH, "w", encoding="utf-8", newline="\n") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)


def active_book(data, book_id=None):
    books = data.get("books", [])
    if book_id:
        for b in books:
            if b["id"] == book_id:
                return b
        raise SystemExit("book not found: " + book_id)
    for b in books:
        if b.get("status") == "reading":
            return b
    raise SystemExit("no active book")


def with_page(url, page):
    """把阅读链接改成 ?printed=N#文件 形式，N 为书页脚上的印刷页码。"""
    if not url or "#" not in url or not page:
        return url
    parts = urlsplit(url)
    q = dict(parse_qsl(parts.query, keep_blank_values=True))
    q.pop("page", None)
    q["printed"] = str(int(page))
    return urlunsplit((parts.scheme, parts.netloc, parts.path or "/", urlencode(q), parts.fragment))


def bar(pct, n=10):
    filled = int(round(pct / 100.0 * n))
    filled = max(0, min(n, filled))
    return "▓" * filled + "░" * (n - filled)


def stats(data):
    book = active_book(data)
    logs = [l for l in data.get("logs", []) if l.get("book") == book["id"] and l.get("pages", 0) > 0]
    total = book.get("total_pages") or 0
    cur = book.get("current_page") or 0
    pct = round(cur * 100.0 / total, 1) if total else 0.0
    active_days = sorted({l["date"] for l in logs})
    n_days = len(active_days)
    total_read = sum(l["pages"] for l in logs)
    avg = round(total_read / n_days, 1) if n_days else 0
    remaining = max(0, total - cur)
    eta = math.ceil(remaining / avg) if avg > 0 and remaining > 0 else (0 if remaining == 0 else None)
    today = now().strftime("%Y-%m-%d")
    today_pages = sum(l["pages"] for l in logs if l["date"] == today)
    # 连续打卡天数（含今天；若今天未读则从昨天往前数）
    d = now().date()
    if today not in active_days:
        d = d - timedelta(days=1)
    streak = 0
    while d.strftime("%Y-%m-%d") in active_days:
        streak += 1
        d = d - timedelta(days=1)
    return {
        "book": book["title"], "id": book["id"], "current_page": cur, "total_pages": total,
        "percent": pct, "bar": bar(pct), "read_days": n_days, "total_read": total_read,
        "avg_pages_per_day": avg, "remaining_pages": remaining, "eta_days": eta,
        "streak": streak, "today_pages": today_pages, "today": today,
        "read_url": with_page(book.get("read_url", SITE), cur),
    }


def main():
    ap = argparse.ArgumentParser()
    sub = ap.add_subparsers(dest="cmd", required=True)
    sub.add_parser("status")
    a = sub.add_parser("add"); a.add_argument("pages", type=int); a.add_argument("--date"); a.add_argument("--book")
    s = sub.add_parser("set-page"); s.add_argument("page", type=int); s.add_argument("--date"); s.add_argument("--book")
    args = ap.parse_args()

    data = load()
    if args.cmd == "status":
        print(json.dumps(stats(data), ensure_ascii=False, indent=2))
        return

    book = active_book(data, getattr(args, "book", None))
    date = getattr(args, "date", None) or now().strftime("%Y-%m-%d")
    if args.cmd == "add":
        delta = args.pages
        book["current_page"] = min(book.get("total_pages") or 10**9, (book.get("current_page") or 0) + delta)
    else:  # set-page
        delta = args.page - (book.get("current_page") or 0)
        book["current_page"] = max(0, min(book.get("total_pages") or 10**9, args.page))
    if delta != 0:
        data.setdefault("logs", []).append(
            {"date": date, "book": book["id"], "pages": delta, "page_after": book["current_page"]}
        )
    book["read_url"] = with_page(book.get("read_url", SITE), book.get("current_page"))
    save(data)
    print(json.dumps(stats(data), ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()