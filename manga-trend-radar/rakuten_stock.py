# -*- coding: utf-8 -*-
"""春うららかな書房 楽天市場店(sid=401104)に、候補記事の作品の在庫があるかを調べる。

楽天の店内検索ページ(search.rakuten.co.jp ... ?sid=401104)を取得し、
ページ内の ld+json(ItemList) から商品名・価格を読む。
検索はあいまい一致で無関係な商品も返すため、商品名に作品名(正規化後)を
含むものだけを「在庫あり」として数える。

単体確認:  python rakuten_stock.py "薬屋のひとりごと" "鬼滅の刃"
"""
import json
import re
import sys
import time
import unicodedata
import urllib.error
import urllib.request
from urllib.parse import quote

SHOP_SID = "401104"
UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
      "(KHTML, like Gecko) Chrome/126.0 Safari/537.36")
_LD_RE = re.compile(
    r'<script type="application/ld\+json">(\{"@context":"https://schema.org/",'
    r'"@type":"ItemList".*?)</script>', re.S)


def _norm(s: str) -> str:
    """比較用に正規化（全半角・大小文字・記号/空白を無視、ヱ→エ等）。"""
    s = unicodedata.normalize("NFKC", s).lower()
    s = s.replace("ヱ", "エ").replace("ヲ", "オ")
    return re.sub(r"[\s・、。,.!！?？「」『』【】()（）\-‐―ー〜~☆★:：/／]", "", s)


def _fetch(keyword: str) -> list[tuple[str, int]]:
    # 空白は + にしないと0件になる
    url = (f"https://search.rakuten.co.jp/search/mall/"
           f"{quote(keyword).replace('%20', '+')}/?sid={SHOP_SID}")
    req = urllib.request.Request(url, headers={"User-Agent": UA})
    # 楽天は時々「アクセス集中」503を返すので、間隔を空けて再試行する
    for attempt in range(3):
        try:
            with urllib.request.urlopen(req, timeout=30) as res:
                html = res.read().decode("utf-8", "replace")
            break
        except urllib.error.HTTPError as e:
            if e.code != 503 or attempt == 2:
                raise
            time.sleep(10 * (attempt + 1))
    m = _LD_RE.search(html)
    if not m:
        return []
    items = []
    for el in json.loads(m.group(1)).get("itemListElement", []):
        it = el.get("item", {})
        try:
            items.append((it["name"], int(float(it["offers"]["price"]))))
        except (KeyError, TypeError, ValueError):
            continue
    return items


def lookup(work: str) -> dict:
    """作品名1つの在庫を調べる。
    戻り値: {"work", "count", "min_price", "sets", "used", "new", "samples", "error"}"""
    res = {"work": work, "count": 0, "min_price": None, "sets": 0,
           "used": 0, "new": 0, "samples": [], "error": None}
    if not work:
        return res
    try:
        items = _fetch(work)
    except Exception as e:
        res["error"] = str(e)
        return res
    key = _norm(work)
    hits = [(n, p) for n, p in items if key and key in _norm(n)]
    res["count"] = len(hits)
    if hits:
        res["min_price"] = min(p for _, p in hits)
        res["sets"] = sum(1 for n, _ in hits if "全巻" in n or "セット" in n)
        res["used"] = sum(1 for n, _ in hits if "中古" in n)
        res["new"] = len(hits) - res["used"]
        res["samples"] = sorted(hits, key=lambda x: x[1])[:3]
    return res


def format_line(r: dict) -> str:
    """通知用の1行。"""
    if not r.get("work"):
        return "楽天在庫: －（対象作品なし）"
    if r.get("error"):
        # 店内検索が0件のとき楽天は「アクセス集中」503を返すことが多い
        if "503" in str(r["error"]):
            return f"楽天在庫: ❓ 確認できず（在庫なしの可能性大）「{r['work']}」"
        return f"楽天在庫: ⚠️確認失敗「{r['work']}」"
    if r["count"] == 0:
        return f"楽天在庫: ❌ なし「{r['work']}」"
    kinds = []
    if r["used"]:
        kinds.append(f"中古{r['used']}")
    if r["new"]:
        kinds.append(f"新品{r['new']}")
    sets = f"・全巻/セット{r['sets']}" if r["sets"] else ""
    more = "+" if r["count"] >= 10 else ""
    return (f"楽天在庫: ✅ {r['count']}{more}件（{'/'.join(kinds)}{sets}・"
            f"¥{r['min_price']:,}〜）「{r['work']}」")


def annotate(candidates: list[dict], wait: float = 4.0) -> None:
    """各候補の c["work"]（作品名、"/"区切りで複数可）を調べ、
    c["stock_line"] に通知用テキストを入れる。失敗しても例外は出さない。"""
    cache: dict[str, dict] = {}
    for c in candidates:
        works = [w.strip() for w in re.split(r"[／/]", c.get("work") or "") if w.strip()]
        if not works:
            c["stock_line"] = format_line({"work": ""})
            continue
        lines = []
        for w in works[:3]:
            if w not in cache:
                cache[w] = lookup(w)
                time.sleep(wait)
            lines.append(format_line(cache[w]))
        c["stock_line"] = "\n   ".join(lines)


if __name__ == "__main__":
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass
    for w in sys.argv[1:]:
        r = lookup(w)
        print(format_line(r))
        for n, p in r["samples"]:
            print(f"     ¥{p:,}  {n[:80]}")
        time.sleep(4)
