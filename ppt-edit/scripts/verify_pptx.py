#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""verify_pptx.py — 编辑后自检：部件完整性 + 内容校验。

用法:
    python -I verify_pptx.py <before.pptx> <after.pptx> [--json plan_report.json]

校验项:
  1. zip 部件对比：是否丢失媒体/图表/SmartArt/嵌入对象
  2. 是否有部件被异常膨胀或缩小
  3. 页数与形状数变化
  4. 若给了报告，核对每个 replace_text 操作的实际命中数

输出 stdout 一行 ASCII 摘要；详细结果写到 <after>.verify.json。
"""
from __future__ import annotations

import argparse
import json
import os
import zipfile

from pptx import Presentation

CRITICAL_PREFIXES = ("ppt/media/", "ppt/charts/", "ppt/diagrams/", "ppt/embeddings/",
                     "ppt/slideMasters/", "ppt/slideLayouts/", "ppt/theme/",
                     "ppt/notesMasters/", "ppt/notesSlides/")


def parts(path):
    out = {}
    with zipfile.ZipFile(path) as z:
        for i in z.infolist():
            out[i.filename] = i.file_size
    return out


def count_shapes(prs):
    n = 0

    def walk(shapes):
        nonlocal n
        for sh in shapes:
            n += 1
            if str(sh.shape_type).startswith("GROUP"):
                walk(sh.shapes)
    for s in prs.slides:
        walk(s.shapes)
    return n


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("before")
    ap.add_argument("after")
    ap.add_argument("--json", dest="report", default=None)
    args = ap.parse_args()

    for p in (args.before, args.after):
        if not os.path.exists(p):
            print("VERIFY_FAIL missing=%s" % p)
            return 2

    before_parts = parts(args.before)
    after_parts = parts(args.after)

    missing = sorted(set(before_parts) - set(after_parts))
    added = sorted(set(after_parts) - set(before_parts))
    critical_missing = [p for p in missing if p.startswith(CRITICAL_PREFIXES)]

    shrunk, grown = [], []
    for name in set(before_parts) & set(after_parts):
        b, a = before_parts[name], after_parts[name]
        if b > 4096 and a < b * 0.6:
            shrunk.append((name, b, a))
        elif a > b * 3 + 65536:
            grown.append((name, b, a))

    pb = Presentation(args.before)
    pa = Presentation(args.after)

    result = {
        "before": {"slides": len(pb.slides), "shapes": count_shapes(pb),
                   "parts": len(before_parts)},
        "after": {"slides": len(pa.slides), "shapes": count_shapes(pa),
                  "parts": len(after_parts)},
        "missing_parts": missing,
        "added_parts": added,
        "critical_missing": critical_missing,
        "suspicious_shrunk": shrunk,
        "suspicious_grown": grown,
        "slides_removed": len(pb.slides) - len(pa.slides),
        "ok": not critical_missing and not shrunk,
    }

    # 操作命中数核对
    if args.report and os.path.exists(args.report):
        with open(args.report, encoding="utf-8") as f:
            rep = json.load(f)
        zero = [r for r in rep.get("report", [])
                if r.get("op") == "replace_text" and r.get("count", 0) == 0]
        result["zero_hit_ops"] = zero
        if zero:
            result["ok"] = False

    out_json = os.path.splitext(args.after)[0] + ".verify.json"
    with open(out_json, "w", encoding="utf-8") as f:
        json.dump(result, f, ensure_ascii=False, indent=2)

    print("VERIFY_%s slides=%d->%d shapes=%d->%d parts=%d->%d missing=%d critical=%d shrunk=%d json=%s" % (
        "OK" if result["ok"] else "WARN",
        result["before"]["slides"], result["after"]["slides"],
        result["before"]["shapes"], result["after"]["shapes"],
        result["before"]["parts"], result["after"]["parts"],
        len(missing), len(critical_missing), len(shrunk), out_json))
    return 0 if result["ok"] else 1


if __name__ == "__main__":
    raise SystemExit(main())
