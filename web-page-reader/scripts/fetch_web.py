#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Fetch a web page with curl (fallback urllib) and extract clean main text.

Usage:
    python -I fetch_web.py <url> [--out DIR] [--max-chars N] [--timeout SEC]

Writes page.html and text.txt into an isolated temp directory and prints one
ASCII-only summary line. Never prints page content (Windows console is GBK).
"""

import argparse
import codecs
import datetime
import html as htmllib
import os
import re
import subprocess
import sys
import tempfile
import urllib.request

UA = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/124.0 Safari/537.36"
)

DROP_TAGS = [
    "script", "style", "noscript", "svg", "iframe", "canvas", "form",
    "button", "nav", "aside", "footer", "header", "template", "select",
]

MAIN_HINTS = [
    "theme-hope-content", "vp-doc", "markdown-body", "entry-content",
    "post-content", "article-content", "rich_media_content", "article-body",
    "content", "article", "main", "post", "doc",
]

SOFTHINT = ""
NBSP = " "


def fetch(url, timeout, out_dir):
    """Return (status, bytes, error). Prefers curl, falls back to urllib."""
    raw_path = os.path.join(out_dir, "page.html")
    status, err = 0, ""
    try:
        proc = subprocess.run(
            ["curl", "-sS", "-L", "--compressed", "--max-time", str(timeout),
             "-A", UA, "-o", raw_path, "-w", "%{http_code}", url],
            capture_output=True, text=True, timeout=timeout + 15,
        )
        if proc.returncode == 0:
            status = int((proc.stdout or "0").strip() or 0)
            if os.path.exists(raw_path):
                with open(raw_path, "rb") as fh:
                    return status, fh.read(), ""
        err = (proc.stderr or "").strip()[:300]
    except Exception as exc:  # curl missing or timed out
        err = "curl: %s" % exc

    try:
        req = urllib.request.Request(url, headers={"User-Agent": UA})
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            data = resp.read()
            status = resp.status
        with open(raw_path, "wb") as fh:
            fh.write(data)
        return status, data, ""
    except Exception as exc:
        return status, b"", (err + " | urllib: %s" % exc).strip(" |")


def decode(data):
    """Try meta charset, then utf-8, then gb18030."""
    candidates = []
    m = re.search(rb'charset=["\']?([\w-]+)', data[:4096], re.I)
    if m:
        candidates.append(m.group(1).decode("ascii", "ignore"))
    candidates += ["utf-8", "gb18030"]
    for enc in candidates:
        try:
            codecs.lookup(enc)
        except LookupError:
            continue
        try:
            return data.decode(enc), enc
        except (UnicodeDecodeError, LookupError):
            continue
    return data.decode("utf-8", "replace"), "utf-8/replace"


def strip_blocks(text, tag):
    return re.sub(r"<%s\b.*?</%s\s*>" % (tag, tag), "", text, flags=re.S | re.I)


def tag_bounds(text, start):
    """Given index of '<' of an opening tag, return index just past its close."""
    m = re.match(r"<([a-zA-Z][\w-]*)\b", text[start:])
    if not m:
        return len(text)
    name = m.group(1).lower()
    depth = 0
    pattern = re.compile(r"</?%s\b[^>]*>" % re.escape(name), re.I)
    for mm in pattern.finditer(text, start):
        if mm.group(0).startswith("</"):
            depth -= 1
            if depth == 0:
                return mm.end()
        elif not mm.group(0).endswith("/>"):
            depth += 1
    return len(text)


def visible_len(block):
    block = re.sub(r"<(script|style)\b.*?</\1\s*>", "", block, flags=re.S | re.I)
    return len(re.sub(r"<[^>]+>", " ", block))


def pick_main(text):
    """Choose the container block with the richest visible text."""
    best_html, best_len = text, visible_len(text)
    seen = set()
    for hint in MAIN_HINTS:
        pat = re.compile(
            r"<(div|article|main|section)\b[^>]*\b(?:class|id)=[\"'][^\"']*%s[^\"']*[\"'][^>]*>"
            % re.escape(hint), re.I)
        for m in pat.finditer(text):
            start = m.start()
            if start in seen:
                continue
            seen.add(start)
            block = text[start:tag_bounds(text, start)]
            length = visible_len(block)
            if length > best_len:
                best_html, best_len = block, length
    return best_html


def code_html_to_text(inner):
    """Convert highlighted <pre> inner HTML to plain code, keeping line breaks.

    Shiki/VuePress emits <span class="line">, Prism emits <span class="token-line">,
    highlight.js emits <div class="line">. Those are the only reliable line
    boundaries; every other tag is inline syntax highlighting and must be
    stripped WITHOUT inserting indentation or newlines.
    """
    inner = re.sub(r"<br\s*/?>", "\n", inner, flags=re.I)
    line_open = re.compile(r'<(?:span|div)\b[^>]*class="[^"]*(?:token-)?line[^"]*"[^>]*>', re.I)
    if line_open.search(inner):
        parts = line_open.split(inner)
        # each part keeps the "\n" that separated it from the next line tag
        lines = [re.sub(r"<[^>]+>", "", p).rstrip("\r\n") for p in parts[1:]]
        while lines and not lines[-1].strip():
            lines.pop()
        return "\n".join(lines)
    inner = re.sub(r'</div>\s*<div\b[^>]*class="[^"]*line[^"]*"[^>]*>', "\n", inner, flags=re.I)
    return re.sub(r"<[^>]+>", "", inner)


def pre_to_text(m):
    inner = code_html_to_text(m.group(1))
    inner = htmllib.unescape(inner).replace(NBSP, " ")
    inner = "\n".join(line.rstrip() for line in inner.split("\n")).strip("\n")
    return "\n\n```\n" + inner + "\n```\n\n"


def table_to_text(m):
    rows = re.findall(r"<tr\b.*?</tr>", m.group(0), flags=re.S | re.I)
    out = []
    for row in rows:
        cells = re.findall(r"<t[hd]\b.*?</t[hd]>", row, flags=re.S | re.I)
        vals = [re.sub(r"\s+", " ", htmllib.unescape(re.sub(r"<[^>]+>", " ", c))).strip()
                for c in cells]
        if any(vals):
            out.append("| " + " | ".join(vals) + " |")
    return "\n\n" + "\n".join(out) + "\n\n" if out else "\n"


def to_text(raw_html):
    text = re.sub(r"<!--.*?-->", "", raw_html, flags=re.S)
    text = re.sub(r"<!\[CDATA\[.*?\]\]>", "", text, flags=re.S)
    text = re.sub(r"<head\b.*?</head\s*>", "", text, flags=re.S | re.I)
    for tag in DROP_TAGS:
        text = strip_blocks(text, tag)

    text = pick_main(text)

    code_slots, table_slots = [], []

    def _code(m):
        code_slots.append(pre_to_text(m))
        return "\n\0CODE%d\0\n" % (len(code_slots) - 1)

    def _table(m):
        table_slots.append(table_to_text(m))
        return "\n\0TABLE%d\0\n" % (len(table_slots) - 1)

    text = re.sub(r"<pre\b[^>]*>(.*?)</pre\s*>", _code, text, flags=re.S | re.I)
    text = re.sub(r"<table\b.*?</table\s*>", _table, text, flags=re.S | re.I)

    text = re.sub(r"<h([1-6])\b[^>]*>", lambda m: "\n\n" + "#" * int(m.group(1)) + " ", text, flags=re.I)
    text = re.sub(r"</h[1-6]\s*>", "\n\n", text, flags=re.I)

    # List items are handled first: <li><p>x</p></li> must become ONE bullet,
    # so paragraph tags inside an <li> are demoted to soft breaks.
    def _list_item(m):
        inner = m.group(1)
        inner = re.sub(r"</?(p|div|span|strong|em)\b[^>]*>", SOFTHINT, inner, flags=re.I)
        inner = re.sub(r"<br\s*/?>", SOFTHINT, inner, flags=re.I)
        inner = re.sub(r"<[^>]+>", "", inner)
        parts = [p.strip() for p in inner.split(SOFTHINT) if p.strip()]
        return "\n- " + " ".join(parts)

    text = re.sub(r"<li\b[^>]*>(.*?)</li\s*>", _list_item, text, flags=re.S | re.I)
    text = re.sub(r"</?(ul|ol)\b[^>]*>", "\n\n", text, flags=re.I)

    # <br> is a soft line break inside one paragraph -> placeholder, not a new paragraph
    text = re.sub(r"<br\s*/?>", SOFTHINT, text, flags=re.I)
    # block-level closers must yield a real paragraph break (blank line)
    text = re.sub(
        r"</(p|div|section|article|main|blockquote|figcaption|dd|dt|tr|table|figure)\s*>",
        "\n\n", text, flags=re.I)
    text = re.sub(r"<blockquote\b[^>]*>", "\n\n> ", text, flags=re.I)
    text = re.sub(r"<[^>]+>", "", text)
    text = htmllib.unescape(text).replace(NBSP, " ").replace("​", "")

    # Build paragraphs before restoring code/table slots so their inner blank
    # lines are never treated as paragraph splits.
    paragraphs = []
    for para in text.split("\n\n"):
        lines = [l.strip() for l in para.replace(SOFTHINT, "\n").split("\n")]
        lines = [l for l in lines if l]
        if not lines:
            continue
        paragraphs.append("\n".join(lines))
    text = "\n\n".join(paragraphs)

    for i, slot in enumerate(code_slots):
        text = text.replace("\0CODE%d\0" % i, slot)
    for i, slot in enumerate(table_slots):
        text = text.replace("\0TABLE%d\0" % i, slot)

    out, blank, in_code, prev = [], 0, False, None
    for line in text.split("\n"):
        if line.strip().startswith("```"):
            in_code = not in_code
            out.append(line.strip())
            blank = 0
            continue
        if in_code:
            out.append(line.rstrip())
            continue
        line = re.sub(r"[ \t]+", " ", line).strip()
        if not line:
            blank += 1
            if blank <= 1 and out:
                out.append("")
            continue
        blank = 0
        if line == prev:
            continue
        out.append(line)
        prev = line
    cleaned = "\n".join(out).strip() + "\n"
    return re.sub(r"\n{3,}", "\n\n", cleaned)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("url")
    ap.add_argument("--out", default="")
    ap.add_argument("--max-chars", type=int, default=200000)
    ap.add_argument("--timeout", type=int, default=30)
    args = ap.parse_args()

    stamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    out_dir = args.out or os.path.join(tempfile.gettempdir(), "web_fetch_" + stamp)
    os.makedirs(out_dir, exist_ok=True)

    status, data, err = fetch(args.url, args.timeout, out_dir)
    if not data:
        print("FETCH_FAIL status=%s err=%s" % (status, err.replace("\n", " ")[:200]))
        return 2

    decoded, enc = decode(data)
    text = to_text(decoded)
    truncated = len(text) > args.max_chars
    if truncated:
        text = text[: args.max_chars] + "\n\n[... truncated ...]\n"

    text_path = os.path.join(out_dir, "text.txt")
    with open(text_path, "w", encoding="utf-8") as fh:
        fh.write(text)

    print("FETCH_OK status=%s bytes=%d enc=%s chars=%d truncated=%s text=%s"
          % (status, len(data), enc, len(text), "yes" if truncated else "no", text_path))
    return 0 if status == 200 else 1


if __name__ == "__main__":
    sys.exit(main())
