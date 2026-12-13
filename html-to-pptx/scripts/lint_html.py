# -*- coding: utf-8 -*-
"""lint_html.py —— 转换前预检：按**实际 DOM 与计算样式**列出 html2pptx 会翻车的地方。

用法::

    python -I lint_html.py 源.html [--select ".slide"] [--json 报告.json]

输出一行摘要 ``LINT_OK issues=7 pages=23 critical=2 report=...``，明细写
``<源文件>.lint.txt``。

关键点：不扫 CSS 文本，而是复用 html2pptx 的 StyleEngine 逐个元素算样式。
只扫 CSS 文本会把 `body{display:flex}` 这类居中用的 flex 也报成错误，
误报率极高；按 DOM 判断才能知道某个 flex 容器是否真的在页面里、有几个子项。

分级：
  CRIT  必然错位或整块丢失，转换前必须改
  WARN  多半会变形，建议改
  INFO  已有对应实现，但需目视确认
"""
from __future__ import annotations

import argparse
import json
import os
import re
import sys

from lxml import html as LH

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import html2pptx as H  # noqa: E402


def load(path):
    with open(path, "rb") as f:
        doc = LH.fromstring(f.read().decode("utf-8", "replace"))
    css = "\n".join(el.text_content() for el in doc.iter("style"))
    rules = H.parse_stylesheet(css, {}, 1)
    vm = H.compute_var_map(rules)
    rules = H.parse_stylesheet(css, vm, 1)
    return doc, H.StyleEngine(rules)


def pick_slides(doc, selectors):
    want = [s.strip().lstrip(".") for s in selectors.split(",") if s.strip()]
    out = []
    for el in doc.iter():
        if not isinstance(el.tag, str):
            continue
        classes = (el.get("class") or "").split()
        if any(c in classes for c in want):
            out.append(el)
    return out


def pos_value(st, key):
    """取 left/top，返回 'abs' 表示已定位，'auto' 表示没写。"""
    v = st.get(key)
    return "auto" if v is None else str(v).strip()


def is_absolute(st):
    return (st.get("position") or "").lower() in ("absolute", "fixed")


def has_size(st):
    return H.num(st.get("width"), None) is not None and H.num(st.get("height"), None) is not None


def visible_children(el, eng, parent_style):
    kids = []
    for c in el:
        if not isinstance(c.tag, str):
            continue
        cs = eng.style_of(c, parent_style)
        if (cs.get("display") or "").lower() == "none":
            continue
        kids.append((c, cs))
    return kids


def scan(doc, eng, slides, base_dir=None):
    issues = []
    check_image._base = base_dir

    def add(level, rule, page, elem, advice, extra=None):
        sel = elem.tag
        cls = (elem.get("class") or "").strip()
        if cls:
            sel += "." + ".".join(cls.split())
        issues.append({
            "level": level, "rule": rule, "page": page,
            "selector": sel, "advice": advice, "extra": extra,
        })

    for idx, slide in enumerate(slides, 1):
        sst = eng.style_of(slide, {})
        for el in slide.iter():
            if not isinstance(el.tag, str):
                continue
            tag = el.tag.lower()
            st = eng.style_of(el, sst)

            if (st.get("display") or "").lower() == "none":
                continue

            # ---- CRIT ----
            disp = (st.get("display") or "").lower()
            if "flex" in disp:
                kids = visible_children(el, eng, st)
                if len(kids) > 1:
                    add("CRIT", "flex", idx, el,
                        "flex 容器有 %d 个可见子项，pptx 里会全部塌到 left:0 叠加。"
                        "改成 position:absolute 并逐块写死 left/width" % len(kids),
                        {"children": len(kids)})

            if (st.get("display") or "").lower() == "grid":
                add("CRIT", "grid", idx, el,
                    "grid 布局 pptx 无对应概念，子项会塌陷。改绝对定位")

            if st.get("clip-path"):
                add("CRIT", "clip-path", idx, el,
                    "clip-path 裁剪的图形会整块丢失。改用 PIL 预渲染 PNG 再 <img> 引用")

            if tag == "svg":
                add("CRIT", "svg", idx, el,
                    "内联 SVG 在 pptx 里会变成空白方块。改用 PNG 素材")

            if tag == "canvas":
                add("CRIT", "canvas", idx, el, "canvas 无法转换，改截图")

            # 缺尺寸只对"有底色/边框的块"才危险：纯文字块靠自动高度是正常用法
            if is_absolute(st):
                # 表格高度由行高决定，缺 height 属正常
                has_bg = (st.get("_bg") is not None or st.get("background-color")) and tag != "table"
                has_border = H.border_spec(st) is not None and tag != "table"
                if has_bg or has_border:
                    miss = []
                    if H.num(st.get("width"), None) is None:
                        miss.append("width")
                    if H.num(st.get("height"), None) is None:
                        miss.append("height")
                    if miss:
                        add("WARN", "abs-no-size", idx, el,
                            "带底色/边框的绝对定位块没写 %s，形状尺寸会算错。"
                            "建议补全显式宽高" % "/".join(miss))

            # ---- WARN ----
            tr = (st.get("transform") or "").lower()
            if "rotate" in tr or "skew" in tr:
                add("WARN", "transform", idx, el,
                    "transform 旋转/斜切：按未变换的外接框落位，视觉会偏。"
                    "重要装饰建议预渲染成图片")

            bgi = st.get("background") or st.get("background-image") or ""
            if "gradient" in bgi:
                add("WARN", "gradient", idx, el,
                    "渐变背景只能取纯色近似。改用纯色或预渲染图片")

            # 绝对定位的图形块却跑了 ::before 绘制（内容为空）
            bf = eng.decls_for(el, "before")
            af = eng.decls_for(el, "after")
            if bf.get("content") is not None or af.get("content") is not None:
                body_text = (el.text or "").strip()
                txt = re.sub(r"\s+", "", el.text_content() or "")
                if not body_text and not txt:
                    add("WARN", "pseudo-graphic", idx, el,
                        "元素自身没文字，视觉全靠 ::before/::after 绘制，转换后会变空白。"
                        "改用真实元素或图片")

            # 文字容器：绝对定位却完全没写宽度，容易算错折行
            if is_absolute(st) and H.num(st.get("width"), None) is None and txt_has(el):
                add("INFO", "no-width-text", idx, el,
                    "文字块未写宽度，按画布右边界开框，折行可能和原图不一致")

            if "nowrap" in str(st.get("white-space") or "").lower():
                add("INFO", "nowrap", idx, el, "nowrap：已关闭自动换行，长文本会溢出，需目视确认")

            if st.get("box-shadow"):
                add("INFO", "box-shadow", idx, el, "box-shadow：只取第一组参数，第二层阴影会丢")

            # ---- 图片：画布比例与内容比例不符是经典坑 ----
            if tag == "img":
                issues.extend(check_image(idx, el, st, add))

    return issues


def check_image(idx, el, st, add):
    """图片宽高比检查。

    常见坑：素材画布四周大量透明留白，CSS 又把宽高写成非原始比例，
    浏览器靠 object-fit:contain 救回来，pptx 里则会被拉伸变形。
    """
    out = []

    def note(level, rule, advice):
        out.append({"level": level, "rule": rule, "page": idx,
                    "selector": el.tag, "advice": advice, "extra": None})

    src = (el.get("src") or "").strip()
    if not src or src.startswith("data:"):
        return out

    base_dir = getattr(check_image, "_base", None)
    if base_dir is None:
        return out

    path = os.path.normpath(os.path.join(base_dir, src.split("?")[0]))
    if not os.path.exists(path):
        note("CRIT", "img-missing", "图片不存在：%s" % src)
        return out

    try:
        from PIL import Image
        with Image.open(path) as im:
            iw, ih = im.size
            alpha = im.convert("RGBA").getchannel("A")
            bbox = alpha.getbbox()
            cw, ch = (bbox[2] - bbox[0], bbox[3] - bbox[1]) if bbox else (iw, ih)
    except Exception:
        return out

    w = H.num(st.get("width"), None)
    h = H.num(st.get("height"), None)
    fit = (st.get("object-fit") or "").lower()

    # 1) CSS 宽高比与画布比例不符
    if w and h:
        css_ratio, img_ratio = w / h, iw / ih
        if abs(css_ratio - img_ratio) / img_ratio > 0.03:
            geo = st.get("_geom") or ""
            tol = (st.get("_tol") or 0)
            note("WARN", "img-ratio",
                 "CSS 宽高 %.0fx%.0f（比例 %.2f）与图片画布 %dx%d（比例 %.2f）不符；"
                 "靠 object-fit:%s 才能不变形，pptx 侧已支持 contain，但建议把素材"
                 "裁成同比例" % (w, h, css_ratio, iw, ih, img_ratio, fit or "未写"))

    # 2) 画布与内容包围盒差异大（透明留白）
    if iw * ih > 0:
        fill = (cw * ch) / float(iw * ih)
        if fill < 0.6:
            note("WARN", "img-padding",
                 "图片画布 %dx%d 但内容只占 %dx%d（填充率 %.0f%%），四周大片透明留白。"
                 "按 CSS 尺寸缩放会让图案变形或偏移，建议先裁掉留白"
                 % (iw, ih, cw, ch, fill * 100))
    return out


def txt_has(el):
    return bool(re.sub(r"\s+", "", el.text_content() or ""))


def dedup(issues):
    seen, out = set(), []
    for it in issues:
        k = (it["level"], it["rule"], it["page"], it["selector"])
        if k in seen:
            continue
        seen.add(k)
        out.append(it)
    return out


def main(argv=None):
    ap = argparse.ArgumentParser(description="HTML 幻灯片转换前预检")
    ap.add_argument("html")
    ap.add_argument("--select", default=".slide, page, slider-page")
    ap.add_argument("--json", action="store_true")
    ap.add_argument("--quiet", action="store_true")
    args = ap.parse_args(argv)

    doc, eng = load(args.html)
    slides = pick_slides(doc, args.select)
    if not slides:
        print("LINT_FAIL reason=no_slides")
        return 2

    issues = dedup(scan(doc, eng, slides,
                        base_dir=os.path.dirname(os.path.abspath(args.html))))
    order = {"CRIT": 0, "WARN": 1, "INFO": 2}
    issues.sort(key=lambda x: (order[x["level"]], x["page"], x["rule"]))

    crit = sum(1 for i in issues if i["level"] == "CRIT")
    warn = sum(1 for i in issues if i["level"] == "WARN")
    info = sum(1 for i in issues if i["level"] == "INFO")

    out_path = os.path.splitext(args.html)[0] + ".lint.txt"
    lines = ["=" * 70,
             "HTML 预检报告  %s" % args.html,
             "页数 %d    CRIT %d    WARN %d    INFO %d" % (len(slides), crit, warn, info),
             "=" * 70]
    for lvl in ("CRIT", "WARN", "INFO"):
        group = [i for i in issues if i["level"] == lvl]
        if not group:
            continue
        lines.append("")
        lines.append("--- %s (%d) ---" % (lvl, len(group)))
        for it in group:
            lines.append("[%s] %-16s 第 %d 页  <%s>" % (lvl, it["rule"], it["page"], it["selector"]))
            lines.append("        " + it["advice"])
    with open(out_path, "w", encoding="utf-8") as f:
        f.write("\n".join(lines))

    if args.json:
        with open(os.path.splitext(args.html)[0] + ".lint.json", "w", encoding="utf-8") as f:
            json.dump(issues, f, ensure_ascii=False, indent=2)

    if not args.quiet:
        for it in issues:
            if it["level"] == "CRIT":
                print("LINT_CRIT rule=%s page=%d sel=%s" % (it["rule"], it["page"], it["selector"]))
    print("LINT_OK issues=%d pages=%d critical=%d warn=%d report=%s"
          % (len(issues), len(slides), crit, warn, out_path))
    return 0 if crit == 0 else 1


if __name__ == "__main__":
    sys.exit(main())
