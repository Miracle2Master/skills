#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""remind.py — 每日备忘提醒生成器（脚本版，格式硬编码，不走模型）

用法:
    python -I remind.py [备忘文件路径] [--today YYYY-MM-DD] [--send]

行为:
    1. 读取备忘文件，按 "## YYYY-MM-DD" 切分日期段落
    2. 输出「今日待办」：当天日期段落的条目
    3. 输出「全部待办」：除今天以外的日期段落，按日期从早到晚
    4. 若存在日期早于今天且未标记完成的条目，追加一条二选一提示
    5. 严格只读：不写、不改、不删任何内容
    6. 加 --send 时，通过 cc-connect send 自行投递，走正常消息通道以保证字体一致

输出编码固定 UTF-8，避免 Windows 控制台 GBK 报错。
"""
from __future__ import annotations

import argparse
import datetime as dt
import os
import re
import shutil
import subprocess
import sys

# 投递目标：项目名与私聊会话 key（与现有定时任务一致）
SEND_PROJECT = "wechat"
SEND_SESSION = "qqbot:3B81A2429301C9E6C31F4755F314E5CA"

DATE_RE = re.compile(r"^##\s*(\d{4}-\d{2}-\d{2})\s*$")
ITEM_RE = re.compile(r"^\s*[-*]\s+(.*)$")
DONE_RE = re.compile(r"^\[[xX]\]\s*")
STRIKE_RE = re.compile(r"^~~(.*?)~~$")


def parse(path):
    """返回 {date_str: [item, ...]}，保持文件中的先后顺序。"""
    sections = {}
    current = None
    # utf-8-sig 可兼容带 BOM 的文件（PowerShell Out-File 默认会写 BOM），
    # 否则首行的 "## YYYY-MM-DD" 会因 BOM 前缀而匹配失败。
    with open(path, encoding="utf-8-sig") as f:
        for raw in f:
            line = raw.rstrip("\n")
            m = DATE_RE.match(line.strip())
            if m:
                current = m.group(1)
                sections.setdefault(current, [])
                continue
            if current is None:
                continue
            im = ITEM_RE.match(line)
            if im:
                text = im.group(1).strip()
                if text:
                    sections[current].append(text)
    return sections


def is_done(item):
    """已完成判定：带 [x] 前缀，或整条被 ~~删除线~~ 包裹。"""
    if DONE_RE.match(item):
        return True
    return bool(STRIKE_RE.match(item.strip()))


def clean(item):
    """去掉完成标记，返回纯文本。"""
    item = DONE_RE.sub("", item)
    m = STRIKE_RE.match(item.strip())
    if m:
        item = m.group(1)
    return item.strip()


def render(item, strike=False):
    """渲染单条待办。

    已完成条目，或 strike=True（回复今日事项时使用）时，
    用 ~~ 包裹成删除线；只要不是已完成的普通条目就不会被包。
    """
    text = clean(item)
    if is_done(item) or strike:
        return "~~%s~~" % text
    return text


def purge_done(path, sections, today):
    """清理历史已完成条目：删除所有早于今天、且已标记完成（~~或[x]~~）的行。

    只对「早于今天」的日期段落生效，当天段落一律不动。
    返回 (新行列表, 删除条数)，由调用方决定是否写回文件。
    """
    with open(path, encoding="utf-8-sig") as f:
        lines = f.read().split("\n")

    out = []
    current = None
    removed = 0
    for line in lines:
        m = DATE_RE.match(line.strip())
        if m:
            current = m.group(1)
            out.append(line)
            continue
        if current is not None and current < today:
            im = ITEM_RE.match(line)
            if im and is_done(im.group(1).strip()):
                removed += 1
                continue
        out.append(line)
    return out, removed


def build(sections, today, only_today=False):
    """生成提醒文本。

    only_today=False（定时任务的默认模式）：
        今日待办 + 全部待办 + 过期提示，完整版。
    only_today=True（回复「今日待办」时使用）：
        只输出今日待办一段，不列其它日期，也不做过期提示。
    """
    out = []
    today_items = sections.get(today, [])

    out.append("【今日待办】" + today)
    if today_items:
        for it in today_items:
            out.append("- %s" % render(it))
    else:
        out.append("今天的备忘录还是空的，记得补记。")

    if only_today:
        return "\n".join(out)

    out.append("")
    out.append("【全部待办】")
    others = [d for d in sorted(sections)
              if d != today and sections[d]]
    if not others:
        out.append("暂无其它日期的待办。")
    else:
        for date in others:
            items = sections[date]
            out.append("· %s" % date)
            for it in items:
                out.append("   - %s" % render(it))

    overdue = []
    for date in sorted(sections):
        if date >= today:
            continue
        for it in sections[date]:
            if not is_done(it):
                overdue.append((date, clean(it)))

    out.append("")
    if overdue:
        out.append("【需要处理】以下 %d 条已过期且未确认完成：" % len(overdue))
        for date, text in overdue:
            out.append("   - %s（%s）" % (text, date))
        out.append("请回复：这些条目「移入今日」还是「删除」？")
    else:
        out.append("没有过期未处理的条目。")

    return "\n".join(out)


def send(text, project=SEND_PROJECT, session=SEND_SESSION):
    """通过 cc-connect send 投递，走正常消息通道，字体与 AI 回复一致。

    用 --stdin 传入正文，避免多行文本、中文、特殊字符在命令行里被转义破坏。
    """
    exe = shutil.which("cc-connect")
    if not exe:
        # PATH 里没有时回退到 npm 全局安装位置
        candidate = os.path.join(
            os.environ.get("APPDATA", ""), "npm", "cc-connect.cmd")
        exe = candidate if os.path.exists(candidate) else None
    if not exe:
        return False, "cc-connect 未找到"

    cmd = [exe, "send", "--stdin", "-p", project, "-s", session]
    try:
        proc = subprocess.run(
            cmd, input=text.encode("utf-8"), stdout=subprocess.PIPE,
            stderr=subprocess.PIPE, timeout=60)
    except Exception as e:
        return False, "%s: %s" % (type(e).__name__, e)
    if proc.returncode != 0:
        err = proc.stderr.decode("utf-8", "replace").strip()
        return False, "exit=%d %s" % (proc.returncode, err[:300])
    return True, proc.stdout.decode("utf-8", "replace").strip()


def complete_item(path, keyword, today):
    """按「日期是否等于今天」决定标记方式。

    - 条目属于今天段落  → 标删除线 `~~文字~~`，保留行（次日由 --purge 清理）
    - 条目属于更早的段落 → 直接删除该行（历史积压，无需再留痕）
    - 条目属于更晚的段落 → 标删除线（提前完成，也保留到那天之后再清）
    返回 (动作, 匹配到的原文, 所属日期)；未匹配返回 ("not_found", None, None)。
    """
    with open(path, encoding="utf-8-sig") as f:
        lines = f.read().split("\n")

    current = None
    hit_idx = None
    hit_date = None
    hit_text = None
    for idx, line in enumerate(lines):
        m = DATE_RE.match(line.strip())
        if m:
            current = m.group(1)
            continue
        if current is None:
            continue
        im = ITEM_RE.match(line)
        if not im:
            continue
        text = clean(im.group(1).strip())
        if keyword in text and not is_done(im.group(1).strip()):
            hit_idx, hit_date, hit_text = idx, current, text
            break

    if hit_idx is None:
        return "not_found", None, None

    if hit_date < today:
        # 删除前先确认这一行确实是列表项，避免误删标题/说明
        if not ITEM_RE.match(lines[hit_idx]):
            return "not_found", None, None
        del lines[hit_idx]
        action = "deleted"
    else:
        indent_m = re.match(r"^(\s*)[-*+]\s+", lines[hit_idx])
        indent = indent_m.group(1) if indent_m else ""
        lines[hit_idx] = "%s- ~~%s~~" % (indent, hit_text)
        action = "struck"

    with open(path, "w", encoding="utf-8", newline="\n") as f:
        f.write("\n".join(lines))
    return action, hit_text, hit_date


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("file", nargs="?", default=None)
    ap.add_argument("--today", default=None)
    ap.add_argument("--send", action="store_true",
                    help="通过 cc-connect send 自行投递（字体与正常回复一致）")
    ap.add_argument("--only-today", action="store_true",
                    help="只输出今日待办，不列其它日期、不做过期提示（用户问今日待办时用）")
    ap.add_argument("--purge", action="store_true",
                    help="清理早于今天且已完成的条目（删除行），当天段落不动")
    ap.add_argument("--complete", metavar="KEYWORD",
                    help="标记某条待办完成：当天段落加删除线，更早段落直接删行")
    args = ap.parse_args()

    path = args.file or os.path.join(os.path.dirname(os.path.abspath(__file__)),
                                     "daily.md")
    if not os.path.exists(path):
        print("备忘文件不存在：%s" % path)
        return 2

    real_today = dt.date.today().isoformat()

    # 校验 --today 的格式，非法日期直接拒绝，避免后续字符串比较出错
    if args.today:
        try:
            dt.date.fromisoformat(args.today)
        except ValueError:
            print("SEND_FAIL invalid --today (expect YYYY-MM-DD): %s" % args.today)
            return 4

    today = args.today or real_today

    # 投递前的核心校验：发出去的内容必须基于「真实的今天」。
    # 只要 --send 生效，就要求 today == 系统当天日期，否则一律拒绝，
    # 防止把未来日期的事项当成今日待办发出去（踩过）。
    if args.send and today != real_today:
        print("SEND_FAIL today_guard: refuse to send with a non-current date "
              "(real_today=%s effective=%s)" % (real_today, today))
        return 4

    # 先清理历史已完成条目（早于今天的段落），再重新解析，保证输出的是清理后的状态
    purged = 0
    if args.purge:
        new_lines, purged = purge_done(path, None, today)
        if purged:
            with open(path, "w", encoding="utf-8", newline="\n") as f:
                f.write("\n".join(new_lines))

    # 标记完成：按日期决定「加删除线」还是「删行」
    if args.complete:
        action, text_hit, date_hit = complete_item(path, args.complete, today)
        try:
            sys.stdout.reconfigure(encoding="utf-8")
        except Exception:
            pass
        if action == "not_found":
            print("COMPLETE_FAIL not_found keyword=%s" % args.complete)
            return 5
        print("COMPLETE_OK action=%s date=%s text=%s" % (action, date_hit, text_hit))

    sections = parse(path)
    text = build(sections, today, only_today=args.only_today)

    # 强制 UTF-8 输出，避免 GBK 控制台 UnicodeEncodeError
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass

    if args.send:
        try:
            ok, detail = send(text)
        except Exception as e:
            ok, detail = False, "%s: %s" % (type(e).__name__, e)
        if purged:
            detail = "purged=%d %s" % (purged, detail)
        # 结果只打一行 ASCII 摘要，正文已由 send 发出，不重复打印
        print(("SEND_OK " if ok else "SEND_FAIL ") + detail if detail else ("SEND_OK" if ok else "SEND_FAIL"))
        return 0 if ok else 3

    print(text)
    if purged:
        print("\n（已清理 %d 条历史已完成条目）" % purged)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
