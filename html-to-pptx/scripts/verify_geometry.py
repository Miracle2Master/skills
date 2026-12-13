# -*- coding: utf-8 -*-
"""verify_geometry.py —— 结构比对：校验 PPTX 里每个形状的位置尺寸是否与 HTML 期望一致。

用法::

    python -I verify_geometry.py 产物.pptx [--geom 产物.geometry.json] [--tol 1]

前提：转换时加 `--dump-geometry`，会写出同名 `.geometry.json`。

为什么用结构比对而不是像素比对：
    像素比对受字体渲染、抗锯齿影响，同一份内容也会有几万像素差异，
    阈值无法设定，判不出真问题。结构比对只比"形状在哪、多大、几个"，
    这些数字在转换时就已经算定了，是确定的判据。

输出::

    GEOM_OK shapes=201 mismatch=0
    GEOM_FAIL shapes=201 mismatch=3
      page=6 idx=8 kind=rect expect=(51.7,516.0,370,330) actual=(0.0,0.0,370,330)
"""
from __future__ import annotations

import argparse
import json
import os
import sys

from pptx import Presentation
from pptx.util import Emu

EMU_PX = 9525.0


def load_geom(path):
    with open(path, "r", encoding="utf-8") as f:
        return json.load(f)


def find_geom(pptx_path, explicit=None):
    if explicit:
        return explicit
    base = os.path.splitext(pptx_path)[0]
    for cand in (base + ".geometry.json", base + ".geometry.JSON"):
        if os.path.exists(cand):
            return cand
    return None


def shape_box(sh):
    """返回 (left, top, width, height)，单位 px；无位置信息的形状返回 None。"""
    try:
        if sh.left is None or sh.top is None:
            return None
        return (sh.left / EMU_PX, sh.top / EMU_PX,
                (sh.width or 0) / EMU_PX, (sh.height or 0) / EMU_PX)
    except Exception:
        return None


def verify(pptx_path, geom_path, tol=1.0, verbose=False):
    g = load_geom(geom_path)
    slide_w, slide_h = g["slide"]
    items = g["items"]

    prs = Presentation(pptx_path)
    # 按页分组期望值，保持转换时的产生顺序
    by_page = {}
    for it in items:
        by_page.setdefault(it["page"], []).append(it)

    # 实际形状按页收集（跳过背景占位与组合内部的间接子项）
    actual_by_page = {}
    for i, slide in enumerate(prs.slides, 1):
        rows = []
        for sh in slide.shapes:
            box = shape_box(sh)
            if box is None:
                continue
            rows.append({"shape": sh, "box": box})
        actual_by_page[i] = rows

    problems = []
    checked = 0

    # --pages 筛选后，pptx 里只有挑出来的那几页，页码是连续的 1..N，
    # 而几何文件记录的是 HTML 里的原始页码。按出现顺序对齐，而不是按页码。
    exp_pages = sorted(by_page.keys())
    act_pages = sorted(actual_by_page.keys())
    page_map = {}
    for pos, pg in enumerate(exp_pages):
        if pos < len(act_pages):
            page_map[pg] = act_pages[pos]
        else:
            page_map[pg] = None

    if len(exp_pages) != len(act_pages):
        problems.append({
            "page": "-", "kind": "page_count",
            "expected": len(exp_pages), "actual": len(act_pages),
            "detail": "slide count mismatch: html=%d pptx=%d"
                      % (len(exp_pages), len(act_pages)),
        })

    for page in exp_pages:
        expects = by_page[page]
        actual = actual_by_page.get(page_map[page]) or []
        if len(expects) != len(actual):
            problems.append({
                "page": page, "kind": "count",
                "expected": len(expects), "actual": len(actual),
                "detail": "shape count mismatch: html=%d pptx=%d"
                          % (len(expects), len(actual)),
            })
        # 两两比对：按序号对齐
        for idx in range(min(len(expects), len(actual))):
            e = expects[idx]
            a = actual[idx]["box"]
            el, et, ew, eh = e["left"], e["top"], e["width"], e["height"]
            al, at, aw, ah = a
            diffs = {
                "left": abs(el - al), "top": abs(et - at),
                "width": abs(ew - aw), "height": abs(eh - ah),
            }
            checked += 1
            worst = max(diffs, key=diffs.get)
            if diffs[worst] > tol:
                problems.append({
                    "page": page, "kind": e["kind"], "index": idx,
                    "expected": (round(el, 1), round(et, 1), round(ew, 1), round(eh, 1)),
                    "actual": tuple(round(v, 1) for v in a),
                    "detail": "%s offset %.1fpx > tol %.1fpx" % (worst, diffs[worst], tol),
                    "text": e.get("text", "")[:20],
                })

        # 越界检查：形状是否超出画布
        for idx, row in enumerate(actual):
            al, at, aw, ah = row["box"]
            if al < -80 or at < -80 or al + aw > slide_w + 80 or at + ah > slide_h + 80:
                problems.append({
                    "page": page, "kind": "out_of_canvas", "index": idx,
                    "actual": tuple(round(v, 1) for v in row["box"]),
                    "detail": "out of canvas %.0fx%.0f" % (slide_w, slide_h),
                })

    return checked, problems


def main(argv=None):
    ap = argparse.ArgumentParser(description="校验 PPTX 形状几何与 HTML 期望是否一致")
    ap.add_argument("pptx")
    ap.add_argument("--geom", default=None)
    ap.add_argument("--tol", type=float, default=1.0, help="允许偏差（px），默认 1")
    ap.add_argument("--json", default=None)
    ap.add_argument("--quiet", action="store_true")
    args = ap.parse_args(argv)

    geom = find_geom(args.pptx, args.geom)
    if not geom or not os.path.exists(geom):
        print("GEOM_FAIL reason=missing_geometry "
              "hint=转换时加 --dump-geometry")
        return 2

    try:
        checked, problems = verify(args.pptx, geom, args.tol)
    except Exception as e:
        print("GEOM_FAIL reason=error detail=%s" % e)
        return 3

    if args.json:
        with open(args.json, "w", encoding="utf-8") as f:
            json.dump(problems, f, ensure_ascii=False, indent=2)

    if problems:
        # 控制台可能是 GBK，中文细节写成 ASCII 摘要，明细走 --json
        if not args.quiet:
            for p in problems[:20]:
                print("  page=%s idx=%s kind=%s expect=%s actual=%s"
                      % (p.get("page"), p.get("index", "-"), p["kind"],
                         p.get("expected"), p.get("actual")))
                print("    " + p["detail"].encode("ascii", "replace").decode("ascii"))
        print("GEOM_FAIL shapes=%d mismatch=%d" % (checked, len(problems)))
        return 1

    print("GEOM_OK shapes=%d mismatch=0 tol=%.1fpx" % (checked, args.tol))
    return 0


if __name__ == "__main__":
    sys.exit(main())
