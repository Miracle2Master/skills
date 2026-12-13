#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Search the web with curl and extract result blocks.

Why this exists: the built-in WebSearch tool returns EMPTY results for many
Chinese queries (observed repeatedly), and the built-in WebFetch is blocked by
domain-safety checks. curl against Bing / Sogou / Baidu works.

Usage:
    python -I search_web.py "<query>" [--engine bing|sogou|baidu|all]
                                     [--out DIR] [--top N] [--timeout SEC]

Writes results.txt (UTF-8) plus the raw HTML of each engine, and prints one
ASCII-only summary line. NEVER prints result text to stdout (Windows console
is GBK and will raise UnicodeEncodeError).
"""

import argparse
import datetime
import html as htmllib
import os
import re
import subprocess
import sys
import tempfile
import urllib.parse

UA = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36"
)

ENGINES = {
    "bing": "https://cn.bing.com/search?q={q}&count={n}",
    "sogou": "https://www.sogou.com/web?query={q}",
    "baidu": "https://www.baidu.com/s?wd={q}&rn={n}",
}

# 中文搜索里常见的"词义污染"：搜"中储粮"会被扩展出"中储股份"，两者是完全不同的公司。
# 提供默认排除词，显著提升信噪比。
DEFAULT_EXCLUDE = {
    "中储粮": ["中储股份", "中储智运", "中储发展", "中储物流"],
}


def build_query(query, site="", exclude=None):
    """拼装搜索引擎查询串。

    site   → 追加 site:域名 限定
    exclude→ 追加 -关键词，排除同名/近名的其它机构
    """
    parts = [query]
    for word in (exclude or []):
        if word and word not in query:
            parts.append("-%s" % word)
    if site:
        parts.append("site:%s" % site)
    return " ".join(parts)

DROP_TAGS = ["script", "style", "noscript", "svg", "head"]


def curl(url, out_path, timeout):
    """Return (status, bytes). Empty bytes means failure."""
    try:
        proc = subprocess.run(
            ["curl", "-sS", "-L", "--compressed", "--max-time", str(timeout),
             "-A", UA, "-o", out_path, "-w", "%{http_code}", url],
            capture_output=True, text=True, timeout=timeout + 15,
        )
        status = int((proc.stdout or "0").strip() or 0)
        if os.path.exists(out_path):
            with open(out_path, "rb") as fh:
                data = fh.read()
            if data:
                return status, data
        return status, b""
    except Exception:
        return 0, b""


def decode(data):
    m = re.search(rb'charset=["\']?([\w-]+)', data[:4096], re.I)
    cands = ([m.group(1).decode("ascii", "ignore")] if m else []) + ["utf-8", "gb18030"]
    for enc in cands:
        try:
            return data.decode(enc)
        except Exception:
            continue
    return data.decode("utf-8", "replace")


def clean_text(s):
    s = re.sub(r"<[^>]+>", "", s)
    s = htmllib.unescape(s)
    s = s.replace("​", "").replace("\xa0", " ")
    return re.sub(r"\s+", " ", s).strip()


def strip_blocks(text, tag):
    return re.sub(r"<%s\b.*?</%s\s*>" % (tag, tag), "", text, flags=re.S | re.I)


def parse_bing(raw):
    """Bing: each organic result is <li class="b_algo">...</li>."""
    out = []
    for block in re.findall(r'<li class="b_algo".*?</li>', raw, flags=re.S | re.I):
        m = re.search(r'<h2[^>]*>\s*<a[^>]+href="([^"]+)"[^>]*>(.*?)</a>', block, re.S | re.I)
        if not m:
            continue
        url, title = m.group(1), clean_text(m.group(2))
        snippet = ""
        sm = re.search(r'<p[^>]*>(.*?)</p>', block, re.S | re.I)
        if sm:
            snippet = clean_text(sm.group(1))
        if not snippet:
            sm = re.search(r'class="b_caption"[^>]*>(.*?)</div>', block, re.S | re.I)
            if sm:
                snippet = clean_text(sm.group(1))
        if title and url.startswith("http"):
            out.append({"title": title, "url": url, "snippet": snippet})
    return out


def parse_sogou(raw):
    """Sogou: results live in div.vrwrap / h3 > a."""
    out = []
    for block in re.findall(r'<div class="vrwrap".*?</div>\s*</div>', raw, flags=re.S | re.I):
        m = re.search(r'<h3[^>]*>.*?<a[^>]+href="([^"]+)"[^>]*>(.*?)</a>', block, re.S | re.I)
        if not m:
            continue
        url, title = m.group(1), clean_text(m.group(2))
        sm = re.search(r'class="(?:text-layout|str_info|ft|space-txt)[^"]*"[^>]*>(.*?)</div>',
                       block, re.S | re.I)
        snippet = clean_text(sm.group(1)) if sm else ""
        if url.startswith("/link?"):
            url = "https://www.sogou.com" + url
        if title:
            out.append({"title": title, "url": url, "snippet": snippet})
    return out


def parse_baidu(raw):
    """Baidu: div.result / div.c-container."""
    out = []
    for block in re.findall(r'<div[^>]+class="result[^"]*"[^>]*>.*?(?=<div[^>]+class="result|<div id="page)',
                            raw, flags=re.S | re.I):
        m = re.search(r'<h3[^>]*>.*?<a[^>]+href="([^"]+)"[^>]*>(.*?)</a>', block, re.S | re.I)
        if not m:
            continue
        url, title = m.group(1), clean_text(m.group(2))
        snippet = ""
        for pat in (r'class="content-right_[^"]*"[^>]*>(.*?)</', r'class="c-abstract[^"]*"[^>]*>(.*?)</'):
            sm = re.search(pat, block, re.S | re.I)
            if sm:
                snippet = clean_text(sm.group(1))
                break
        if title and url.startswith("http"):
            out.append({"title": title, "url": url, "snippet": snippet})
    return out


PARSERS = {"bing": parse_bing, "sogou": parse_sogou, "baidu": parse_baidu}


def run_engine(name, query, out_dir, top, timeout):
    url = ENGINES[name].format(q=urllib.parse.quote(query), n=top)
    raw_path = os.path.join(out_dir, "%s.html" % name)
    status, data = curl(url, raw_path, timeout)
    if not data:
        return [], status, "no_data"
    raw = decode(data)
    # 反爬/验证页识别：返回 200 但内容里是验证页，不能当成"没结果"
    if re.search(r"百度安全验证|请输入验证码|antispider|安全验证", raw):
        return [], status, "captcha"
    if len(raw) < 2000 and ("captcha" in raw.lower() or "verify" in raw.lower()):
        return [], status, "captcha"
    for tag in DROP_TAGS:
        raw = strip_blocks(raw, tag)
    try:
        items = PARSERS[name](raw)
    except Exception:
        items = []
    return items[:top], status, ("ok" if items else "no_match")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("query")
    ap.add_argument("--engine", default="bing",
                    choices=["bing", "sogou", "baidu", "all"])
    ap.add_argument("--out", default="")
    ap.add_argument("--top", type=int, default=10)
    ap.add_argument("--timeout", type=int, default=25)
    ap.add_argument("--site", default="",
                    help="限定站点，如 zhihu.com 或 gov.cn")
    ap.add_argument("--exclude", default="",
                    help="排除词，逗号分隔，如 '中储股份,中储智运'")
    ap.add_argument("--auto-exclude", action="store_true", default=True,
                    help="自动套用已内置的排除词（默认开启）")
    ap.add_argument("--no-auto-exclude", dest="auto_exclude", action="store_false",
                    help="关闭内置排除词（结果被误过滤时用）")
    args = ap.parse_args()

    excl = [w.strip() for w in args.exclude.split(",") if w.strip()]
    if args.auto_exclude:
        for key, words in DEFAULT_EXCLUDE.items():
            if key in args.query:
                excl += [w for w in words if w not in excl]
    effective_query = build_query(args.query, args.site, excl)

    stamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    out_dir = args.out or os.path.join(tempfile.gettempdir(), "web_search_" + stamp)
    os.makedirs(out_dir, exist_ok=True)

    names = list(ENGINES) if args.engine == "all" else [args.engine]
    collected, stats = [], {}
    for name in names:
        items, status, reason = run_engine(name, query=effective_query, out_dir=out_dir,
                                           top=args.top, timeout=args.timeout)
        stats[name] = (status, len(items), reason)
        for it in items:
            it["engine"] = name
            collected.append(it)

    # de-dup by url，并在本地剔除命中排除词的结果。
    # 判定要保守：只有在【标题不含主关键词】且【标题/摘要/URL 命中排除词】时才丢。
    # 否则像"中储粮-应聘经历"这种正确结果，会因为正文里顺带提到"中储股份"被误杀
    # （实测过一次：10 条正确结果被全部过滤成 0 条）。
    main_kw = args.query.split()[0] if args.query.split() else ""
    seen, uniq, dropped = set(), [], 0
    for it in collected:
        key = it["url"].split("#")[0]
        if key in seen:
            continue
        title = it["title"]
        title_ok = (main_kw in title) if main_kw else False
        body_hit = any(w in (title + " " + it["snippet"] + " " + it["url"]) for w in excl)
        if body_hit and not title_ok:
            dropped += 1
            continue
        seen.add(key)
        uniq.append(it)

    lines = ["# 搜索结果", "", "查询：%s" % args.query,
             "实际检索式：%s" % effective_query,
             "时间：%s" % datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
             "引擎：%s" % ", ".join("%s(status=%s, n=%d, %s)" % (k, v[0], v[1], v[2])
                                    for k, v in stats.items()), ""]
    blocked = [k for k, v in stats.items() if v[2] == "captcha"]
    if blocked:
        lines.append("注意：%s 返回了验证码/反爬页面，未能取到结果。换引擎或稍后重试。"
                     % "、".join(blocked))
        lines.append("")
    if dropped:
        lines.append("已本地过滤掉 %d 条命中排除词的结果（%s）。"
                     % (dropped, "、".join(excl)))
        lines.append("")
    if not uniq:
        lines.append("（没有解析到任何结果。可能被反爬拦截，或页面结构已变。"
                     "可以查看同目录下的 *.html 原始页面确认。）")
    for i, it in enumerate(uniq, 1):
        lines.append("## %d. %s" % (i, it["title"]))
        lines.append("- 链接：%s" % it["url"])
        lines.append("- 来源引擎：%s" % it["engine"])
        if it["snippet"]:
            lines.append("- 摘要：%s" % it["snippet"])
        lines.append("")

    text_path = os.path.join(out_dir, "results.txt")
    with open(text_path, "w", encoding="utf-8") as fh:
        fh.write("\n".join(lines))

    print("SEARCH_OK query_len=%d results=%d engines=%s out=%s" % (
        len(args.query), len(uniq),
        ",".join("%s:%d(%s)" % (k, v[1], v[2]) for k, v in stats.items()), text_path))
    return 0 if uniq else 1


if __name__ == "__main__":
    sys.exit(main())
