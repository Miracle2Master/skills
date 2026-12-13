#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""inspect_pptx.py — 只读导出 PPTX 结构清单。

用法:
    python -I inspect_pptx.py <file.pptx> [--out DIR] [--text-only]

输出:
    <out>/structure.json   完整结构（UTF-8）
    <out>/structure.txt    人读摘要（UTF-8）
    stdout                 一行 ASCII 摘要，供程序判断

控制台为 GBK，脚本绝不向 stdout 打印中文正文。
"""
from __future__ import annotations

import argparse
import json
import os
import sys
import tempfile
import time
import zipfile

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.oxml.ns import qn


A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def emu(v):
    return None if v is None else int(v)


def run_info(run):
    f = run.font
    rPr = getattr(f, "_rPr", None)
    ea = None
    latin = None
    ea_size = None
    if rPr is not None:
        node = rPr.find(qn("a:ea"))
        if node is not None:
            ea = node.get("typeface")
        node = rPr.find(qn("a:latin"))
        if node is not None:
            latin = node.get("typeface")
        # 字号可能只写在 a:rPr 的 sz 上
        if rPr.get("sz"):
            ea_size = int(rPr.get("sz")) / 100.0
    try:
        color = str(f.color.rgb) if f.color and f.color.type is not None else None
    except Exception:
        color = None
    return {
        "text": run.text,
        "size_pt": run.font.size.pt if run.font.size else ea_size,
        "bold": run.font.bold,
        "italic": run.font.italic,
        "underline": run.font.underline,
        "latin": latin,
        "ea": ea,
        "color": color,
    }


def para_info(p):
    runs = [run_info(r) for r in p.runs]
    align = None
    try:
        align = str(p.alignment) if p.alignment is not None else None
    except Exception:
        pass
    return {"level": p.level, "align": align, "text": p.text, "runs": runs}


def table_info(tbl):
    rows, cols = len(tbl.rows), len(tbl.columns)
    cells = [[tbl.cell(r, c).text for c in range(cols)] for r in range(rows)]
    return {"rows": rows, "cols": cols, "cells": cells}


def chart_info(chart):
    out = {"chart_type": str(chart.chart_type), "has_title": chart.has_title}
    try:
        out["title"] = chart.chart_title.text_frame.text if chart.has_title else None
    except Exception:
        out["title"] = None
    plots = []
    for plot in chart.plots:
        cats = []
        try:
            cats = [str(c) for c in plot.categories]
        except Exception:
            pass
        series = []
        for s in plot.series:
            vals = []
            try:
                vals = [None if v is None else float(v) for v in s.values]
            except Exception:
                pass
            series.append({"name": s.name, "values": vals})
        plots.append({"categories": cats, "series": series})
    out["plots"] = plots
    # 内嵌工作簿
    try:
        wb = chart.part.chart_workbook
        out["embedded_workbook"] = (wb is not None)
    except Exception:
        out["embedded_workbook"] = None
    return out


def shape_info(shape, depth=0, parent_id=None):
    kind = str(shape.shape_type)
    item = {
        "shape_id": shape.shape_id,
        "name": shape.name,
        "kind": kind,
        "depth": depth,
        "parent_id": parent_id,
        "left": emu(shape.left),
        "top": emu(shape.top),
        "width": emu(shape.width),
        "height": emu(shape.height),
        "has_text": False,
        "paragraphs": [],
        "children": [],
    }
    if shape.has_text_frame:
        tf = shape.text_frame
        item["has_text"] = True
        item["text"] = tf.text
        item["word_wrap"] = tf.word_wrap
        try:
            item["auto_size"] = str(tf.auto_size) if tf.auto_size is not None else None
        except Exception:
            item["auto_size"] = None
        item["paragraphs"] = [para_info(p) for p in tf.paragraphs]
    if getattr(shape, "has_table", False) and shape.has_table:
        item["table"] = table_info(shape.table)
    if getattr(shape, "has_chart", False) and shape.has_chart:
        item["chart"] = chart_info(shape.chart)
    if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
        try:
            item["image"] = {
                "filename": shape.image.filename,
                "size": list(shape.image.size),
                "content_type": shape.image.content_type,
            }
        except Exception:
            item["image"] = None
    if getattr(shape, "has_smartart", False) if hasattr(shape, "has_smartart") else False:
        item["smartart"] = True
    # 组合形状递归
    if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
        item["children"] = [shape_info(s, depth + 1, shape.shape_id) for s in shape.shapes]
    # 图形框内的 SmartArt 通过 XML 判定（python-pptx 不提供 API）
    try:
        xml = shape._element.xml
        if "diagram" in xml and "graphicFrame" in xml:
            item["smartart_xml"] = True
    except Exception:
        pass
    return item


DGM_NS = "http://schemas.openxmlformats.org/drawingml/2006/diagram"


def smartart_nodes(shape, slide_part):
    """SmartArt 文本不在 slide xml 里，需读取 ppt/diagrams/dataN.xml。"""
    relids_tag = "{%s}relIds" % DGM_NS
    node = None
    for el in shape._element.iter():
        if el.tag == relids_tag:
            node = el
            break
    if node is None:
        return None
    dm_rid = node.get("{%s}dm" % R_NS)
    if not dm_rid or dm_rid not in slide_part.rels:
        return None
    part = slide_part.rels[dm_rid].target_part
    try:
        from lxml import etree
        root = etree.fromstring(part.blob)
    except Exception as e:
        return {"error": str(e)}
    nodes = []
    for pt in root.iter("{%s}pt" % DGM_NS):
        if pt.get("modelId") is None or pt.get("type") is not None:
            continue
        texts = [(t.text or "") for t in pt.iter("{%s}t" % A_NS)]
        nodes.append("".join(texts))
    return {"part": str(part.partname), "nodes": nodes}


def collect(shapes, out=None, depth=0, parent=None, slide_part=None):
    out = [] if out is None else out
    for sh in shapes:
        info = shape_info(sh, depth, parent)
        if info.get("smartart_xml") and slide_part is not None:
            info["smartart"] = smartart_nodes(sh, slide_part)
        out.append(info)
    return out


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("file")
    ap.add_argument("--out", default=None)
    ap.add_argument("--text-only", action="store_true")
    args = ap.parse_args()

    path = os.path.abspath(args.file)
    outdir = args.out or os.path.join(
        tempfile.gettempdir(), "pptx_inspect_%s" % time.strftime("%Y%m%d_%H%M%S"))
    os.makedirs(outdir, exist_ok=True)

    prs = Presentation(path)
    data = {
        "file": path,
        "size_bytes": os.path.getsize(path),
        "slide_width": emu(prs.slide_width),
        "slide_height": emu(prs.slide_height),
        "slide_count": len(prs.slides),
        "slides": [],
    }

    with zipfile.ZipFile(path) as z:
        names = z.namelist()
    data["parts"] = {
        "total": len(names),
        "media": len([n for n in names if n.startswith("ppt/media/")]),
        "charts": [n for n in names if n.startswith("ppt/charts/") and n.endswith(".xml")],
        "embeddings": [n for n in names if "embeddings/" in n],
        "diagrams": [n for n in names if "diagrams/" in n],
        "slides": len([n for n in names if n.startswith("ppt/slides/slide")
                       and n.endswith(".xml")]),
    }

    for idx, s in enumerate(prs.slides, 1):
        notes = None
        if s.has_notes_slide:
            try:
                notes = s.notes_slide.notes_text_frame.text
            except Exception:
                notes = None
        slide_item = {
            "index": idx,
            "layout": s.slide_layout.name,
            "slide_id": s.slide_id,
            "notes": notes,
            "shapes": collect(s.shapes, slide_part=s.part),
        }
        data["slides"].append(slide_item)

    jpath = os.path.join(outdir, "structure.json")
    with open(jpath, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)

    # 人读摘要
    lines = []
    lines.append("文件: %s" % path)
    lines.append("尺寸: %.2f x %.2f 英寸 | 页数: %d" %
                 (data["slide_width"] / 914400, data["slide_height"] / 914400, len(prs.slides)))
    p = data["parts"]
    lines.append("部件: 共%d | 图片%d | 图表%d | 表格内嵌%d | SmartArt%d" %
                 (p["total"], p["media"], len(p["charts"]), len(p["embeddings"]), len(p["diagrams"])))
    for sl in data["slides"]:
        lines.append("")
        lines.append("=== 第 %d 页  layout=%s ===" % (sl["index"], sl["layout"]))
        if sl["notes"]:
            lines.append("  备注: %s" % sl["notes"].replace("\n", " | ")[:120])
        for sh in sl["shapes"]:
            _dump_shape(lines, sh, "  ")
    tpath = os.path.join(outdir, "structure.txt")
    with open(tpath, "w", encoding="utf-8") as f:
        f.write("\n".join(lines))

    print("INSPECT_OK slides=%d shapes=%d json=%s text=%s" % (
        len(prs.slides),
        sum(len(sl["shapes"]) for sl in data["slides"]),
        jpath, tpath))


def _dump_shape(lines, sh, pad):
    flags = []
    if sh.get("has_text"):
        flags.append("text")
    if "table" in sh:
        flags.append("table %dx%d" % (sh["table"]["rows"], sh["table"]["cols"]))
    if "chart" in sh:
        flags.append("chart")
    if "image" in sh:
        flags.append("picture")
    if sh.get("smartart_xml"):
        flags.append("smartart")
    head = "%s#%s %s [%s]" % (pad, sh["shape_id"], sh["name"], sh["kind"])
    if flags:
        head += " {" + ", ".join(flags) + "}"
    lines.append(head)
    if sh.get("has_text") and sh.get("text", "").strip():
        for i, para in enumerate(sh["paragraphs"]):
            if not para["text"].strip():
                continue
            runs_desc = []
            for r in para["runs"]:
                desc = "%.1fpt" % r["size_pt"] if r["size_pt"] else "?"
                if r["bold"]:
                    desc += ",B"
                if r["ea"]:
                    desc += ",ea=%s" % r["ea"]
                if r["latin"]:
                    desc += ",latin=%s" % r["latin"]
                runs_desc.append(desc)
            lines.append("%s  p%d: %s" % (pad, i, para["text"].replace("\n", "\\n")[:160]))
            if len(para["runs"]) > 1:
                lines.append("%s      runs: %s" % (pad, " | ".join(runs_desc)))
    if "table" in sh:
        for row in sh["table"]["cells"][:4]:
            lines.append("%s  | %s" % (pad, " | ".join(c[:20] for c in row)))
    if "chart" in sh:
        for plot in sh["chart"]["plots"]:
            lines.append("%s  cats: %s" % (pad, ", ".join(plot["categories"][:8])))
            for s in plot["series"]:
                lines.append("%s  series %s: %s" % (pad, s["name"], s["values"][:8]))
    sa = sh.get("smartart")
    if isinstance(sa, dict) and sa.get("nodes"):
        lines.append("%s  smartart %s: %s" % (
            pad, sa.get("part", ""), " | ".join(n for n in sa["nodes"][:8])))
    for ch in sh.get("children", []):
        _dump_shape(lines, ch, pad + "  ")


if __name__ == "__main__":
    main()
