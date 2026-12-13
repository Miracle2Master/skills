#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""edit_pptx.py — 按 JSON 计划对 PPTX 执行批量修改。

用法:
    python -I edit_pptx.py <plan.json> [--dry-run]

计划结构见 SKILL.md「编辑操作」章节。

设计原则:
  1. 只改目标节点，其余 XML 原样保留。
  2. 文字替换按 run 进行，保留字号/颜色/加粗；跨 run 的短语也能命中。
  3. 写盘前自动备份；写入前检查文件是否被占用。
  4. 所有中文只写入 UTF-8 文件，stdout 仅输出 ASCII 摘要。
"""
from __future__ import annotations

import argparse
import copy
import json
import os
import re
import shutil
import sys
import time
import zipfile
from typing import Any

from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.opc.packuri import PackURI
from pptx.oxml.ns import qn
from pptx.parts.chart import ChartPart
from pptx.parts.embeddedpackage import EmbeddedXlsxPart
from pptx.util import Emu, Pt

A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
R_ID = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"


# ---------------------------------------------------------------- 工具函数

def log(msg):
    """所有可读日志写入文件，避免 Windows 控制台 GBK 编码错误。"""
    LOGS.append(msg)


LOGS: list[str] = []


def parse_slide_spec(spec, total):
    """'1-5,8' / 'all' / [1,3] → set[int]（1 基）"""
    if spec is None or spec == "all" or spec is True:
        return set(range(1, total + 1))
    if isinstance(spec, int):
        return {spec}
    if isinstance(spec, (list, tuple)):
        return {int(x) for x in spec}
    out = set()
    for part in str(spec).split(","):
        part = part.strip()
        if not part:
            continue
        if "-" in part:
            a, b = part.split("-", 1)
            out.update(range(int(a), int(b) + 1))
        else:
            out.add(int(part))
    return {i for i in out if 1 <= i <= total}


def is_locked(path):
    """判断文件是否被 Office 占用。

    两层判断：
      1. Office 会在同目录创建 ~$<name> 所有者文件，这是最可靠的信号；
      2. 能否以独占方式打开。
    只用第 2 条不够——PowerPoint 打开文件时并不持有独占写锁。
    """
    if not os.path.exists(path):
        return False, "missing"
    d = os.path.dirname(path) or "."
    base = os.path.basename(path)
    owner = os.path.join(d, "~$" + base)
    owner_short = os.path.join(d, "~$" + base[2:]) if len(base) > 2 else None
    for cand in (owner, owner_short):
        if cand and os.path.exists(cand):
            return True, "owner_file:%s" % os.path.basename(cand)
    if not os.access(path, os.W_OK):
        return True, "readonly_attribute"
    try:
        with open(path, "r+b"):
            pass
    except PermissionError:
        return True, "locked"
    except OSError as e:
        return True, "oserror:%s" % e
    return False, "ok"


def iter_shapes(shapes, depth=0):
    """递归遍历形状（含组合内部）。"""
    for sh in shapes:
        yield sh, depth
        if sh.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from iter_shapes(sh.shapes, depth + 1)


def shape_matches(sh, ids, names, depth_ok=True):
    if ids and sh.shape_id not in ids:
        return False
    if names and sh.name not in names:
        return False
    return True


def iter_text_frames(slide):
    """产出 (shape, text_frame)，含表格单元格。"""
    for sh, _ in iter_shapes(slide.shapes):
        if sh.has_text_frame and sh.text_frame is not None:
            yield sh, sh.text_frame
        if getattr(sh, "has_table", False) and sh.has_table:
            for row in sh.table.rows:
                for cell in row.cells:
                    yield sh, cell.text_frame


# ------------------------------------------------- 跨 run 文本替换（保格式）

def replace_in_paragraph(para, pattern, repl, regex=False, limit=0):
    """在同一段落内替换文本，格式化跟随首个命中 run。返回替换次数。"""
    runs = para.runs
    if not runs:
        return 0
    full = "".join(r.text for r in runs)
    if not full:
        return 0

    # 字符 → run 位置映射
    owner = []
    for ri, r in enumerate(runs):
        owner.extend([ri] * len(r.text))

    # 收集命中：(起, 止, 替换文本)
    hits = []
    if regex:
        for m in re.finditer(pattern, full):
            try:
                new_text = m.expand(repl)
            except re.error:
                new_text = repl
            hits.append((m.start(), m.end(), new_text))
    else:
        start = 0
        while True:
            i = full.find(pattern, start)
            if i < 0:
                break
            hits.append((i, i + len(pattern), repl))
            start = i + len(pattern)
    if not hits:
        return 0
    if limit:
        hits = hits[:limit]

    count = 0
    # 从后往前处理，避免前面替换导致后面位置偏移
    for (s, e, new_text) in reversed(hits):
        if s >= len(owner) or e - 1 >= len(owner) or e <= s:
            continue
        ri_s, ri_e = owner[s], owner[e - 1]

        def _start_of(k):
            return sum(len(runs[j].text) for j in range(k))

        off_s = s - _start_of(ri_s)
        off_e = e - _start_of(ri_s)

        first = runs[ri_s]
        head = first.text[:off_s]
        last_local_end = e - _start_of(ri_e)
        tail = runs[ri_e].text[last_local_end:]

        if ri_s == ri_e:
            first.text = head + new_text + tail
        else:
            first.text = head + new_text
            for k in range(ri_s + 1, ri_e):
                runs[k].text = ""
            runs[ri_e].text = tail
        count += 1
    return count


def set_run_font(run, latin=None, ea=None, size=None, bold=None, italic=None,
                 color=None, underline=None):
    f = run.font
    if size is not None:
        f.size = Pt(float(size))
    if bold is not None:
        f.bold = bool(bold)
    if italic is not None:
        f.italic = bool(italic)
    if underline is not None:
        f.underline = bool(underline)
    if color is not None:
        f.color.rgb = RGBColor.from_string(str(color).lstrip("#").upper())
    if latin is not None:
        f.name = latin
    if ea is not None:
        _set_ea(run, ea)


def _set_ea(run, typeface):
    """python-pptx 不提供东亚字体 API，直接写 a:ea 节点。"""
    rPr = run.font._rPr
    node = rPr.find(qn("a:ea"))
    if node is None:
        node = rPr.makeelement(qn("a:ea"), {})
        latin = rPr.find(qn("a:latin"))
        anchor = latin if latin is not None else rPr.find(qn("a:cs"))
        if anchor is not None:
            anchor.addnext(node)
        else:
            rPr.append(node)
    node.set("typeface", typeface)


# ------------------------------------------------------------- 形状查找

def find_shape(slide, shape_id=None, name=None, kind=None, required=True):
    hits = []
    for sh, _ in iter_shapes(slide.shapes):
        if shape_id is not None and sh.shape_id != shape_id:
            continue
        if name is not None and sh.name != name:
            continue
        if kind == "chart" and not getattr(sh, "has_chart", False):
            continue
        if kind == "table" and not getattr(sh, "has_table", False):
            continue
        if kind == "picture" and sh.shape_type != MSO_SHAPE_TYPE.PICTURE:
            continue
        hits.append(sh)
    if not hits:
        if required:
            raise KeyError("shape not found: id=%s name=%s kind=%s" % (shape_id, name, kind))
        return None
    return hits[0]


# ------------------------------------------------------------- 图表深克隆

def clone_chart_part(slide_part, chart_shape):
    """把图表及其内嵌工作簿复制成独立部件，避免复制页共享同一图表。"""
    rid = chart_shape._element.xpath(".//c:chart")[0].get(R_ID)
    orig = slide_part.rels[rid].target_part
    pkg = slide_part.package
    taken = {str(p.partname) for p in pkg.iter_parts()}

    def next_uri(pattern, ext):
        i = 2
        while True:
            candidate = pattern.format(i=i) + ext
            if candidate not in taken:
                taken.add(candidate)
                return PackURI(candidate)
            i += 1

    try:
        wb_orig = orig.part_related_by(RT.PACKAGE)
        wb_new = EmbeddedXlsxPart.load(
            next_uri("/ppt/embeddings/Microsoft_Excel_Sheet{i}", ".xlsx"),
            wb_orig.content_type, pkg, wb_orig.blob)
    except Exception:
        return None

    ch_new = ChartPart.load(
        next_uri("/ppt/charts/chart{i}", ".xml"), orig.content_type, pkg, orig.blob)
    ch_new.relate_to(wb_new, RT.PACKAGE)

    new_rid = slide_part.relate_to(ch_new, RT.CHART)
    chart_shape._element.xpath(".//c:chart")[0].set(R_ID, new_rid)
    return ch_new


def duplicate_slide(prs, index):
    """index 为 1 基。返回新 slide 对象。"""
    src = prs.slides[index - 1]
    # 与源页使用同一版式，保证继承的配色/字体一致；随后移除自动插入的占位符
    dst = prs.slides.add_slide(src.slide_layout)
    for sh in list(dst.shapes):
        sh._element.getparent().remove(sh._element)

    tree = dst.shapes._spTree
    for el in list(src.shapes._spTree):
        tag = el.tag.split("}")[-1]
        if tag in ("nvGrpSpPr", "grpSpPr", "extLst"):
            continue
        tree.append(copy.deepcopy(el))

    # 关系重映射：逐元素按 rId 对应复制
    rid_map = {}
    for rId, rel in src.part.rels.items():
        if rel.reltype in (RT.SLIDE_LAYOUT, RT.NOTES_SLIDE):
            continue
        rid_map[rId] = dst.part.relate_to(
            rel.target_part, rel.reltype, is_external=rel.is_external)
    rel_attrs = (R_ID,
                 "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed",
                 "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}link")
    for node in tree.iter():
        for attr, val in list(node.attrib.items()):
            if attr in rel_attrs and val in rid_map:
                node.set(attr, rid_map[val])

    # 备注
    if src.has_notes_slide:
        try:
            dst.notes_slide.notes_text_frame.text = src.notes_slide.notes_text_frame.text
        except Exception:
            pass

    # 组合内的图表也要解耦
    for sh, _ in iter_shapes(dst.shapes):
        if getattr(sh, "has_chart", False) and sh.has_chart:
            try:
                clone_chart_part(dst.part, sh)
            except Exception as e:
                log("chart clone failed on duplicated slide: %s" % e)
    return dst


def move_slide(prs, frm, to):
    lst = prs.slides._sldIdLst
    ids = list(lst)
    if not (1 <= frm <= len(ids) and 1 <= to <= len(ids)):
        raise ValueError("slide index out of range")
    el = ids[frm - 1]
    lst.remove(el)
    ref = list(lst)[to - 1] if to - 1 < len(lst) else None
    if ref is None:
        lst.append(el)
    else:
        ref.addprevious(el)


def delete_slide(prs, index):
    lst = prs.slides._sldIdLst
    ids = list(lst)
    if not (1 <= index <= len(ids)):
        raise ValueError("slide index out of range")
    el = ids[index - 1]
    rId = el.get(qn("r:id"))
    lst.remove(el)
    try:
        prs.part.drop_rel(rId)
    except Exception:
        pass


# ------------------------------------------------------------- 操作实现

def op_replace_text(prs, op, report):
    total = len(prs.slides)
    slides = parse_slide_spec(op.get("slides"), total)
    ids = set(op.get("shape_ids") or [])
    names = set(op.get("names") or [])
    scope = op.get("scope", "text")     # text | notes | all
    find = op["find"]
    repl = op.get("replace", "")
    regex = bool(op.get("regex"))
    limit = int(op.get("limit") or 0)
    count = 0
    for idx, slide in enumerate(prs.slides, 1):
        if idx not in slides:
            continue
        if scope in ("text", "all"):
            for sh, tf in iter_text_frames(slide):
                if ids or names:
                    if not shape_matches(sh, ids, names):
                        continue
                for para in tf.paragraphs:
                    count += replace_in_paragraph(para, find, repl, regex, limit)
        if scope in ("notes", "all") and slide.has_notes_slide:
            for para in slide.notes_slide.notes_text_frame.paragraphs:
                count += replace_in_paragraph(para, find, repl, regex, limit)
    report.append({"op": "replace_text", "find": find, "count": count})
    log("replace_text %r -> %r : %d 处" % (find, repl, count))


def _apply_font_to_frame(tf, _para_filter=None, **kw):
    n = 0
    for para in tf.paragraphs:
        if _para_filter is not None and not _para_filter(para):
            continue
        for run in para.runs:
            set_run_font(run, **kw)
            n += 1
    return n


def op_set_font(prs, op, report):
    total = len(prs.slides)
    slides = parse_slide_spec(op.get("slides"), total)
    ids = set(op.get("shape_ids") or [])
    names = set(op.get("names") or [])
    match = op.get("match")
    regex = bool(op.get("regex"))
    kw = {k: op[k] for k in ("latin", "ea", "size", "bold", "italic", "color", "underline")
          if k in op}
    count = 0
    for idx, slide in enumerate(prs.slides, 1):
        if idx not in slides:
            continue
        for sh, tf in iter_text_frames(slide):
            if (ids or names) and not shape_matches(sh, ids, names):
                continue
            # match 作用于段落级：只改命中段落，避免误伤同框其它段落
            if match:
                if regex:
                    pf = lambda p: re.search(match, p.text) is not None
                else:
                    pf = lambda p: match in p.text
            else:
                pf = None
            count += _apply_font_to_frame(tf, _para_filter=pf, **kw)
    report.append({"op": "set_font", "runs": count})
    log("set_font 应用 %d 个 run" % count)


def _role_of(sh, depth=0):
    try:
        if sh.is_placeholder:
            t = str(sh.placeholder_format.type)
            if "TITLE" in t:
                return "title"
    except Exception:
        pass
    name = sh.name or ""
    if "标题" in name or "Title" in name:
        return "title"
    if "备注" in name:
        return "notes"
    return "body"


def op_restyle(prs, op, report):
    """统一版式风格：按角色套用字体/字号/颜色。"""
    total = len(prs.slides)
    slides = parse_slide_spec(op.get("slides"), total)
    roles = op.get("roles", ["body"])
    spec = op.get("style", {})
    kw = {k: spec[k] for k in ("latin", "ea", "size", "bold", "italic", "color")
          if k in spec}
    count = 0
    for idx, slide in enumerate(prs.slides, 1):
        if idx not in slides:
            continue
        for sh, depth in iter_shapes(slide.shapes):
            if not sh.has_text_frame:
                continue
            role = _role_of(sh, depth)
            if role not in roles:
                continue
            count += _apply_font_to_frame(sh.text_frame, **kw)
    report.append({"op": "restyle", "runs": count})
    log("restyle %s 应用 %d 个 run" % (roles, count))


def op_set_table_cell(prs, op, report):
    slide = prs.slides[op["slide"] - 1]
    sh = find_shape(slide, op.get("shape_id"), op.get("name"), kind="table")
    changed = 0
    for cell_spec in op["cells"]:
        cell = sh.table.cell(int(cell_spec["row"]), int(cell_spec["col"]))
        tf = cell.text_frame
        # 保留首个 run 的格式
        first_run = None
        for p in tf.paragraphs:
            for r in p.runs:
                if r.text.strip():
                    first_run = r
                    break
            if first_run:
                break
        text = str(cell_spec["text"])
        for p in tf.paragraphs[1:]:
            p._p.getparent().remove(p._p)
        p0 = tf.paragraphs[0]
        for r in list(p0.runs)[1:]:
            r._r.getparent().remove(r._r)
        if p0.runs:
            p0.runs[0].text = text
        else:
            run = p0.add_run()
            run.text = text
            if first_run is not None:
                run.font.size = first_run.font.size
                run.font.bold = first_run.font.bold
                if first_run.font.name:
                    run.font.name = first_run.font.name
                _copy_ea(first_run, run)
        changed += 1
    report.append({"op": "set_table_cell", "cells": changed})
    log("set_table_cell 修改 %d 个单元格" % changed)


def _copy_ea(src_run, dst_run):
    try:
        node = src_run.font._rPr.find(qn("a:ea"))
        if node is not None and node.get("typeface"):
            _set_ea(dst_run, node.get("typeface"))
    except Exception:
        pass


def op_replace_table(prs, op, report):
    slide = prs.slides[op["slide"] - 1]
    sh = find_shape(slide, op.get("shape_id"), op.get("name"), kind="table")
    rows = op["rows"]
    tbl = sh.table
    if len(rows) > len(tbl.rows):
        raise ValueError("rows exceed table size: %d > %d" % (len(rows), len(tbl.rows)))
    n = 0
    for r, row in enumerate(rows):
        for c, val in enumerate(row):
            if c >= len(tbl.columns):
                break
            tbl.cell(r, c).text = str(val)
            n += 1
    report.append({"op": "replace_table", "cells": n})
    log("replace_table 写入 %d 个单元格" % n)


def count_part_refs(prs, target_part):
    """统计整个包内有多少条关系指向 target_part（复制页会共享同一部件）。"""
    n = 0
    for part in prs.part.package.iter_parts():
        try:
            for rel in part.rels.values():
                if not rel.is_external and rel.target_part is target_part:
                    n += 1
        except Exception:
            continue
    return n


def op_set_chart_data(prs, op, report):
    slide = prs.slides[op["slide"] - 1]
    sh = find_shape(slide, op.get("shape_id"), op.get("name"), kind="chart")
    # 若多个幻灯片共享同一图表部件（复制页常见），先解耦，避免改一处波及多处
    decoupled = False
    try:
        refs = count_part_refs(prs, sh.chart.part)
        if refs > 1:
            clone_chart_part(slide.part, sh)
            decoupled = True
            log("set_chart_data 检测到共享图表部件（%d 处引用），已克隆解耦" % refs)
    except Exception as e:
        log("chart decouple skipped: %s" % e)
    chart = sh.chart
    cd = CategoryChartData()
    cd.categories = op.get("categories") or []
    for s in op.get("series", []):
        cd.add_series(s.get("name", ""), tuple(s.get("values", [])))
    chart.replace_data(cd)
    if op.get("title") is not None:
        chart.has_title = True
        chart.chart_title.text_frame.text = str(op["title"])
    report.append({"op": "set_chart_data", "slide": op["slide"],
                   "series": len(op.get("series", [])), "decoupled": decoupled})
    log("set_chart_data 更新图表：%d 个系列" % len(op.get("series", [])))


def op_set_notes(prs, op, report):
    slide = prs.slides[op["slide"] - 1]
    slide.notes_slide.notes_text_frame.text = str(op.get("text", ""))
    report.append({"op": "set_notes", "slide": op["slide"]})
    log("set_notes 更新第 %d 页备注" % op["slide"])


def op_duplicate_slide(prs, op, report):
    pos = int(op["slide"])
    dst = duplicate_slide(prs, pos)
    if op.get("move_to"):
        new_index = len(prs.slides)
        move_slide(prs, new_index, int(op["move_to"]))
    report.append({"op": "duplicate_slide", "from": pos, "shapes": len(dst.shapes)})
    log("duplicate_slide 复制第 %d 页" % pos)


def op_delete_slide(prs, op, report):
    for idx in sorted(parse_slide_spec(op.get("slides"), len(prs.slides)), reverse=True):
        delete_slide(prs, idx)
        log("delete_slide 删除第 %d 页" % idx)
    report.append({"op": "delete_slide", "slides": op.get("slides")})


def op_move_slide(prs, op, report):
    move_slide(prs, int(op["from"]), int(op["to"]))
    report.append({"op": "move_slide", "from": op["from"], "to": op["to"]})
    log("move_slide %s -> %s" % (op["from"], op["to"]))


def op_replace_image(prs, op, report):
    slide = prs.slides[op["slide"] - 1]
    sh = find_shape(slide, op.get("shape_id"), op.get("name"), kind="picture")
    new_path = op["path"]
    if not os.path.exists(new_path):
        raise FileNotFoundError(new_path)
    img_part, rId = slide.part.get_or_add_image_part(new_path)
    blip = sh._element.find(".//" + qn("a:blip"))
    blip.set(qn("r:embed"), rId)
    if op.get("fit", True):
        try:
            from PIL import Image
            with Image.open(new_path) as im:
                w, h = im.size
            ratio = w / h if h else 1
            box_ratio = sh.width / sh.height if sh.height else 1
            if ratio > box_ratio:
                new_h = int(sh.width / ratio)
                sh.top = sh.top + int((sh.height - new_h) / 2)
                sh.height = Emu(new_h)
            else:
                new_w = int(sh.height * ratio)
                sh.left = sh.left + int((sh.width - new_w) / 2)
                sh.width = Emu(new_w)
        except Exception as e:
            log("image fit skipped: %s" % e)
    report.append({"op": "replace_image", "slide": op["slide"], "shape": sh.name})
    log("replace_image 替换第 %d 页图片 %s" % (op["slide"], sh.name))


def op_add_textbox(prs, op, report):
    slide = prs.slides[op["slide"] - 1]
    unit = 914400 if op.get("unit", "in") == "in" else 12700   # in | pt
    box = slide.shapes.add_textbox(
        int(float(op.get("left", 1)) * unit), int(float(op.get("top", 1)) * unit),
        int(float(op.get("width", 4)) * unit), int(float(op.get("height", 1)) * unit))
    tf = box.text_frame
    tf.word_wrap = True
    lines = str(op.get("text", "")).split("\n")
    tf.paragraphs[0].text = lines[0]
    for line in lines[1:]:
        tf.add_paragraph().text = line
    kw = {k: op[k] for k in ("latin", "ea", "size", "bold", "color") if k in op}
    if kw:
        _apply_font_to_frame(tf, **kw)
    report.append({"op": "add_textbox", "slide": op["slide"], "name": box.name})
    log("add_textbox 在第 %d 页新增文本框 %s" % (op["slide"], box.name))


def op_set_smartart(prs, op, report):
    """改写 SmartArt 节点文本。

    SmartArt 的文本不在 slide xml，而在 ppt/diagrams/dataN.xml；同时
    ppt/diagrams/drawingN.xml 保存渲染缓存，两处都要改，否则打开后仍显示旧文字。
    """
    from lxml import etree
    DGM_NS = "http://schemas.openxmlformats.org/drawingml/2006/diagram"
    slide = prs.slides[op["slide"] - 1]
    sh = find_shape(slide, op.get("shape_id"), op.get("name"))
    relids_tag = "{%s}relIds" % DGM_NS
    node = None
    for el in sh._element.iter():
        if el.tag == relids_tag:
            node = el
            break
    if node is None:
        raise ValueError("shape %r is not a SmartArt graphic" % sh.name)
    dm_rid = node.get(R_ID.replace("}id", "}dm"))
    dm_part = slide.part.rels[dm_rid].target_part

    root = etree.fromstring(dm_part.blob)
    targets = op.get("nodes")            # [{"index":1,"text":"..."}] 或按 find/replace
    changed = 0
    pt_nodes = [pt for pt in root.iter("{%s}pt" % DGM_NS)
                if pt.get("modelId") and pt.get("type") is None]

    if targets:
        for spec in targets:
            i = int(spec["index"])
            if not (1 <= i <= len(pt_nodes)):
                raise ValueError("smartart node index out of range: %d (total %d)"
                                 % (i, len(pt_nodes)))
            tnode = pt_nodes[i - 1].find(".//{%s}t" % A_NS)
            if tnode is None:
                raise ValueError("smartart node %d has no text node" % i)
            tnode.text = str(spec["text"])
            changed += 1
    elif op.get("find") is not None:
        find = op["find"]
        repl = str(op.get("replace", ""))
        for pt in pt_nodes:
            tnode = pt.find(".//{%s}t" % A_NS)
            if tnode is not None and tnode.text and find in tnode.text:
                tnode.text = tnode.text.replace(find, repl)
                changed += 1
    dm_part._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8",
                                   standalone=True)

    # 同步渲染缓存
    cache_changed = 0
    for rid, rel in slide.part.rels.items():
        if rel.reltype.endswith("/diagramDrawing"):
            part = rel.target_part
            droot = etree.fromstring(part.blob)
            old_texts = [t.text for t in droot.iter("{%s}t" % A_NS)]
            if targets:
                # 缓存按出现顺序对应节点，逐一替换
                idx = 0
                for t in droot.iter("{%s}t" % A_NS):
                    idx += 1
                    for spec in targets:
                        if int(spec["index"]) == idx:
                            t.text = str(spec["text"])
                            cache_changed += 1
            elif op.get("find") is not None:
                for t in droot.iter("{%s}t" % A_NS):
                    if t.text and op["find"] in t.text:
                        t.text = t.text.replace(op["find"], str(op.get("replace", "")))
                        cache_changed += 1
            part._blob = etree.tostring(droot, xml_declaration=True, encoding="UTF-8",
                                        standalone=True)
    report.append({"op": "set_smartart", "nodes": changed, "cache": cache_changed})
    log("set_smartart 修改 %d 个节点（缓存 %d）" % (changed, cache_changed))


OPS = {
    "replace_text": op_replace_text,
    "set_font": op_set_font,
    "restyle": op_restyle,
    "set_table_cell": op_set_table_cell,
    "replace_table": op_replace_table,
    "set_chart_data": op_set_chart_data,
    "set_notes": op_set_notes,
    "duplicate_slide": op_duplicate_slide,
    "delete_slide": op_delete_slide,
    "move_slide": op_move_slide,
    "replace_image": op_replace_image,
    "add_textbox": op_add_textbox,
    "set_smartart": op_set_smartart,
}


# -------------------------------------------------------------- 主流程

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("plan")
    ap.add_argument("--dry-run", action="store_true")
    args = ap.parse_args()

    with open(args.plan, encoding="utf-8") as f:
        plan = json.load(f)

    src = os.path.abspath(plan["file"])
    if not os.path.exists(src):
        print("EDIT_FAIL missing_file")
        return 2

    locked, why = is_locked(src)
    if locked:
        print("EDIT_FAIL file_locked=%s" % src)
        return 3

    out = plan.get("out")
    out = os.path.abspath(out) if out else src
    dry = args.dry_run or plan.get("dry_run", False)

    prs = Presentation(src)
    before = {"slides": len(prs.slides),
              "shapes": sum(1 for s in prs.slides for _ in iter_shapes(s.shapes))}

    report = []
    errors = []
    for i, op in enumerate(plan.get("ops", []), 1):
        name = op.get("op")
        fn = OPS.get(name)
        if fn is None:
            errors.append({"op": name, "error": "unknown op"})
            log("未知操作: %s" % name)
            continue
        try:
            fn(prs, op, report)
        except Exception as e:
            errors.append({"op": name, "index": i, "error": "%s: %s" % (type(e).__name__, e)})
            log("操作 %s 失败: %s: %s" % (name, type(e).__name__, e))

    after = {"slides": len(prs.slides),
             "shapes": sum(1 for s in prs.slides for _ in iter_shapes(s.shapes))}

    result = {
        "file": src,
        "out": out,
        "dry_run": dry,
        "before": before,
        "after": after,
        "report": report,
        "errors": errors,
        "log": LOGS,
    }

    base, ext = os.path.splitext(out)
    result_path = plan.get("report") or (base + ".edit_report.json")
    with open(result_path, "w", encoding="utf-8") as f:
        json.dump(result, f, ensure_ascii=False, indent=2)

    if not dry:
        if out == src and plan.get("backup", True):
            bdir = os.path.join(os.path.dirname(src), "pptx_backup")
            os.makedirs(bdir, exist_ok=True)
            stamp = time.strftime("%Y%m%d_%H%M%S")
            shutil.copy2(src, os.path.join(bdir, "%s.%s%s" % (
                os.path.splitext(os.path.basename(src))[0], stamp, ext)))
        prs.save(out)

    print("EDIT_OK dry_run=%s slides=%d->%d shapes=%d->%d errors=%d report=%s" % (
        dry, before["slides"], after["slides"], before["shapes"], after["shapes"],
        len(errors), result_path))
    return 1 if errors else 0


if __name__ == "__main__":
    sys.exit(main())
