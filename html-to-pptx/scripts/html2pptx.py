# -*- coding: utf-8 -*-
"""html2pptx.py —— 把 HTML 幻灯片按原坐标 1:1 重建为可编辑 PPTX。

用法::

    python -I html2pptx.py 源.html -o 输出.pptx [--report 报告.txt]
                            [--viewport 960x540] [--select ".slide"]
                            [--skip "#hud"] [--no-omit-background]

设计原则：不重新设计版式，只把 CSS 的 left/top/width/height/bg/字号/颜色
逐条翻译成 EMU 和 Pt。所有产出都是 pptx 原生对象（形状、文本框、表格、图片）。
公式不在本脚本范围，见 omml.py。
"""
from __future__ import annotations

import argparse
import os
import re
import sys

from lxml import html as LH
from pptx import Presentation
from pptx.util import Emu, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR, MSO_AUTO_SIZE
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn
from lxml import etree

try:
    from PIL import Image, ImageFont
except ImportError:
    Image = None
    ImageFont = None

# ============================================================
# 常量
# ============================================================
PX_EMU = 9525                      # 1 CSS px = 9525 EMU (96 dpi)
DEFAULT_W, DEFAULT_H = 960, 540

INLINE_TAGS = {
    "span", "b", "strong", "i", "em", "u", "s", "sub", "sup", "br",
    "a", "font", "small", "big", "code", "mark", "abbr", "cite", "q",
}
BLOCK_TEXT_TAGS = {"p", "div", "li", "h1", "h2", "h3", "h4", "h5", "h6",
                   "td", "th", "dd", "dt", "blockquote", "figcaption"}
SKIP_TAGS = {"script", "style", "link", "meta", "head", "title", "noscript"}
DEFAULT_SKIP_SELECTORS = ["#hud", ".no-print", ".hud"]

NO_LINE_START = "，。、；：？！）】》」』”’,.;:?!)]}>%‰℃"
NO_LINE_END = "（【《「『“‘([{<"

# PowerPoint 的字符步进比 PIL 实测略宽，留 3% 余量，否则会被二次折行
WRAP_SAFETY = 0.97

FONT_FILES = {
    "microsoft yahei": ("msyh.ttc", "msyhbd.ttc"),
    "微软雅黑": ("msyh.ttc", "msyhbd.ttc"),
    "simhei": ("simhei.ttf", "simhei.ttf"),
    "黑体": ("simhei.ttf", "simhei.ttf"),
    "simsun": ("simsun.ttc", "simsun.ttc"),
    "宋体": ("simsun.ttc", "simsun.ttc"),
    "times new roman": ("times.ttf", "timesbd.ttf"),
    "arial": ("arial.ttf", "arialbd.ttf"),
    "cambria math": ("cambria.ttc", "cambriab.ttf"),
    "cambria": ("cambria.ttc", "cambriab.ttf"),
    "calibri": ("calibri.ttf", "calibrib.ttf"),
    "segoe ui symbol": ("seguisym.ttf", "seguisym.ttf"),
    "segoe ui": ("segoeui.ttf", "segoeuib.ttf"),
}
FONT_DIR = os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts")

LATIN_FONT_NAMES = {
    "microsoft yahei", "times new roman", "arial", "cambria math", "cambria",
    "calibri", "segoe ui symbol", "segoe ui", "helvetica", "verdana",
    "tahoma", "courier new", "georgia", "consolas",
}
CJK_FONT_NAMES = {
    "微软雅黑", "黑体", "宋体", "楷体", "仿宋", "等线", "思源黑体",
    "pingfang sc", "hiragino sans gb", "noto sans cjk sc", "dengxian",
}

NAMED_COLORS = {
    "black": "#000000", "white": "#FFFFFF", "red": "#FF0000",
    "green": "#008000", "blue": "#0000FF", "gray": "#808080",
    "grey": "#808080", "silver": "#C0C0C0", "navy": "#000080",
    "teal": "#008080", "orange": "#FFA500", "purple": "#800080",
    "yellow": "#FFFF00", "maroon": "#800000", "olive": "#808000",
    "lime": "#00FF00", "aqua": "#00FFFF", "fuchsia": "#FF00FF",
    "transparent": "transparent",
}


# ============================================================
# 小工具
# ============================================================
def num(v, default=0.0):
    """从 '12px' / '12' / '50%' 取数值（百分比返回 None，需调用方处理）。"""
    if v is None:
        return default
    v = str(v).strip()
    m = re.match(r"^(-?\d+(?:\.\d+)?)\s*(px|pt|em|rem|%|)?$", v)
    if not m:
        return default
    val = float(m.group(1))
    unit = m.group(2) or ""
    if unit == "%":
        return None
    if unit == "pt":
        return val * 96.0 / 72.0
    if unit in ("em", "rem"):
        return None
    return val


def px(v, default=0.0):
    r = num(v, None)
    return default if r is None else r


def emu(v):
    return Emu(int(round(v * PX_EMU)))


def pt_from_px(v):
    return Pt(v * 0.75)


def parse_color(val, under=None):
    """解析 CSS 颜色，返回 RGBColor 或 None（transparent）。"""
    if not val:
        return None
    val = str(val).strip().lower()
    if val in ("none", "transparent", "inherit", "initial", ""):
        return None
    if val in NAMED_COLORS:
        val = NAMED_COLORS[val]
        if val == "transparent":
            return None
    m = re.match(r"^#([0-9a-f]{3,8})$", val)
    if m:
        h = m.group(1)
        if len(h) == 3:
            h = "".join(c * 2 for c in h)
        elif len(h) == 4:
            h = "".join(c * 2 for c in h[:3])
        if len(h) >= 6:
            return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))
    m = re.match(r"^rgba?\(([^)]+)\)$", val)
    if m:
        parts = [p.strip() for p in re.split(r"[,\s/]+", m.group(1)) if p.strip()]
        try:
            r, g, b = (int(float(parts[i])) for i in range(3))
        except Exception:
            return None
        alpha = float(parts[3]) if len(parts) > 3 else 1.0
        if alpha <= 0.01:
            return None
        base = under if under is not None else (255, 255, 255)
        if alpha < 0.999:
            r = int(round(r * alpha + base[0] * (1 - alpha)))
            g = int(round(g * alpha + base[1] * (1 - alpha)))
            b = int(round(b * alpha + base[2] * (1 - alpha)))
        return RGBColor(max(0, min(255, r)), max(0, min(255, g)), max(0, min(255, b)))
    return None


def rgb_tuple(c):
    return (c[0], c[1], c[2]) if c is not None else None


# ============================================================
# CSS 解析
# ============================================================
class Rule:
    __slots__ = ("selector", "parts", "spec", "decls", "pseudo", "origin")

    def __init__(self, selector, parts, spec, decls, pseudo, origin):
        self.selector = selector
        self.parts = parts
        self.spec = spec
        self.decls = decls
        self.pseudo = pseudo
        self.origin = origin


def split_decls(text):
    out = {}
    for chunk in re.split(r";(?![^(]*\))", text):
        if ":" not in chunk:
            continue
        k, v = chunk.split(":", 1)
        k = k.strip().lower()
        v = v.strip()
        if k and not v.endswith("!important"):
            out[k] = v
        elif k:
            out[k] = v[: -len("!important")].strip()
    return out


def selector_specificity(sel):
    ids = len(re.findall(r"#[\w-]+", sel))
    classes = len(re.findall(r"\.[\w-]+", sel))
    classes += len(re.findall(r":[\w-]+", sel))
    tags = len(re.findall(r"(?:^|[\s>+~])([a-zA-Z][\w-]*)", sel))
    return (ids, classes, tags)


def parse_selector_parts(sel):
    """把 '.a .b:hover' 拆成 [('.a',None), ('.b','hover')]"""
    parts = []
    for tok in re.split(r"\s*>\s*|\s+", sel.strip()):
        if not tok or tok in (">", "+", "~"):
            continue
        m = re.match(r"^(.*?)(::?[a-zA-Z-]+(?:\([^)]*\))?)?$", tok)
        base = m.group(1) if m else tok
        pseudo = m.group(2) if m else None
        parts.append((base, pseudo.lstrip(":") if pseudo else None))
    return parts


def strip_media(css):
    """去掉 @media / @supports 块的内容但保留外层规则；@font-face 直接丢弃。"""
    css = re.sub(r"/\*.*?\*/", "", css, flags=re.S)
    for _ in range(6):
        new = re.sub(r"@(media|supports|font-face|keyframes|page)[^{]*\{", "@@BLOCK@@{", css)
        if new == css:
            break
        # 必须先把替换结果赋回 css，_drop_balanced 才找得到 @@BLOCK@@ 标记
        css = _drop_balanced(new)
    return css


def _drop_balanced(css):
    out, i, n = [], 0, len(css)
    while i < n:
        if css.startswith("@@BLOCK@@", i):
            depth, j = 0, i + len("@@BLOCK@@")
            while j < n:
                if css[j] == "{":
                    depth += 1
                elif css[j] == "}":
                    depth -= 1
                    if depth == 0:
                        j += 1
                        break
                j += 1
            i = j
            continue
        out.append(css[i])
        i += 1
    return "".join(out)


def parse_stylesheet(css, var_map, origin=0):
    css = strip_media(css)
    rules = []
    for m in re.finditer(r"([^{}]+)\{([^{}]*)\}", css):
        sels, body = m.group(1).strip(), m.group(2)
        if sels.startswith("@") or not body.strip():
            continue
        decls = split_decls(body)
        decls = {k: resolve_vars(v, var_map) for k, v in decls.items()}
        for sel in sels.split(","):
            sel = sel.strip()
            if not sel:
                continue
            pseudo = None
            m2 = re.search(r"::?(before|after)\b", sel)
            if m2:
                pseudo = m2.group(1)
                sel_base = re.sub(r"::?(before|after)\b", "", sel).strip()
            else:
                sel_base = sel
            parts = parse_selector_parts(sel_base)
            if not parts:
                continue
            rules.append(Rule(sel, parts, selector_specificity(sel_base),
                              decls, pseudo, origin))
    return rules


def resolve_vars(val, var_map):
    if "var(" not in val:
        return val

    def rep(m):
        name = m.group(1).strip()
        return var_map.get(name, "")
    return re.sub(r"var\(\s*(--[\w-]+)\s*(?:,\s*([^)]*))?\)",
                  lambda m: var_map.get(m.group(1).strip(), (m.group(2) or "").strip()),
                  val)


def compute_var_map(rules):
    vm = {}
    for r in rules:
        if r.pseudo is not None:
            continue
        if any(p[0] in (":root", "html", "body", "*") or p[1] == "root"
               for p in r.parts):
            for k, v in r.decls.items():
                if k.startswith("--"):
                    vm[k] = v
    for _ in range(3):
        vm = {k: resolve_vars(v, vm) for k, v in vm.items()}
    return vm


def match_part(el, part):
    """part = (compound_selector, pseudo_class)"""
    base, pseudo = part
    if base and base != "*":
        cls_req = re.findall(r"\.([\w-]+)", base)
        id_req = re.findall(r"#([\w-]+)", base)
        tag_req = re.match(r"^([a-zA-Z][\w-]*)", base)
        for c in cls_req:
            if c not in (el.get("class") or "").split():
                return False
        for i in id_req:
            if el.get("id") != i:
                return False
        if tag_req and (el.tag or "").lower() != tag_req.group(1).lower():
            return False
        for attr, want in re.findall(r"\[([\w-]+)(?:=[\"']?([^\"'\]]+)[\"']?)?\]", base):
            got = el.get(attr)
            if got is None:
                return False
            if want and got != want:
                return False
    if pseudo:
        return match_pseudo(el, pseudo)
    return True


def match_pseudo(el, pseudo):
    if pseudo == "root":
        return (el.tag or "").lower() == "html"
    sibs = [s for s in el.getparent() if isinstance(s.tag, str)]
    idx = sibs.index(el) + 1
    if pseudo == "first-child":
        return idx == 1
    if pseudo == "last-child":
        return idx == len(sibs)
    m = re.match(r"nth-child\((\d+)\)", pseudo)
    if m:
        return idx == int(m.group(1))
    m = re.match(r"nth-child\((odd|even)\)", pseudo)
    if m:
        return (idx % 2 == 1) if m.group(1) == "odd" else (idx % 2 == 0)
    if pseudo in ("hover", "active", "focus", "visited", "before", "after"):
        return False
    return True


def matches(el, parts):
    """从右到左匹配后代链。"""
    if not parts:
        return False
    if not match_part(el, parts[-1]):
        return False
    if len(parts) == 1:
        return True
    rest = parts[:-1]
    node = el.getparent()
    while node is not None:
        if isinstance(node.tag, str) and match_part(node, rest[-1]):
            if len(rest) == 1:
                return True
            if matches(node, rest):
                return True
        node = node.getparent()
    return False


INHERIT_PROPS = {"color", "font-size", "font-family", "font-weight", "font-style",
                 "line-height", "text-align", "letter-spacing", "visibility"}


class StyleEngine:
    def __init__(self, rules):
        self.rules = sorted(rules, key=lambda r: (r.spec, r.origin))

    def decls_for(self, el, pseudo=None):
        best = {}     # prop -> (spec, origin, value)
        for r in self.rules:
            if r.pseudo != pseudo:
                continue
            if not matches(el, r.parts):
                continue
            key = (r.spec, r.origin)
            for k, v in r.decls.items():
                cur = best.get(k)
                if cur is None or key >= (cur[0], cur[1]):
                    best[k] = (r.spec, r.origin, v)
        out = {k: v[2] for k, v in best.items()}
        inline = el.get("style")
        if inline and pseudo is None:
            out.update(split_decls(inline))
        return out

    def style_of(self, el, parent_style, pseudo=None):
        own = self.decls_for(el, pseudo)
        st = {}
        for prop in INHERIT_PROPS:
            st[prop] = own.get(prop, parent_style.get(prop))
        st.update(own)
        st.setdefault("font-size", parent_style.get("font-size", "16px"))
        st.setdefault("color", parent_style.get("color", "#000000"))
        # 背景不继承：只认元素自身的 background(-color)
        bgc = None
        if pseudo is None:
            bgc = parse_color(own.get("background-color"))
            if bgc is None and own.get("background"):
                m = re.search(
                    r"(#[0-9a-fA-F]{3,8}|rgba?\([^)]+\)|[a-zA-Z]+)\s*$",
                    own["background"])
                bgc = parse_color(m.group(1)) if m else None
        st["_bg"] = bgc
        st["_page_bg"] = parent_style.get("_page_bg")
        return st



def box_side(st, side, prefix="padding"):
    """解析 padding/margin 简写。

    CSS 简写 1~4 个值：上 / 上下+左右 / 上+左右+下 / 上+右+下+左。
    只认 padding-left 这类单边属性是不够的，绝大多数样式表都写简写。
    """
    one = st.get("%s-%s" % (prefix, side))
    if one is not None:
        return px(one, 0)
    raw = st.get(prefix)
    if not raw:
        return 0.0
    parts = [v for v in str(raw).split() if v]
    if not parts:
        return 0.0
    try:
        vals = [px(v, 0) for v in parts]
    except Exception:
        return 0.0
    idx = {"top": 0, "right": 1, "bottom": 2, "left": 3}[side]
    if len(vals) == 1:
        return vals[0]
    if len(vals) == 2:
        return vals[0] if side in ("top", "bottom") else vals[1]
    if len(vals) == 3:
        return vals[0] if side == "top" else (vals[2] if side == "bottom" else vals[1])
    return vals[idx]


# ============================================================
# 字体与测宽
# ============================================================
class Measurer:
    def __init__(self):
        self.cache = {}
        self.ready = ImageFont is not None

    def _load(self, family, bold, size):
        key = (family, bold, int(round(size)))
        if key in self.cache:
            return self.cache[key]
        f = None
        if self.ready and family:
            stem = FONT_FILES.get(family.lower().strip())
            if stem:
                name = stem[1] if bold else stem[0]
                path = os.path.join(FONT_DIR, name)
                if not os.path.exists(path):
                    path = os.path.join(FONT_DIR, stem[0])
                try:
                    f = ImageFont.truetype(path, int(round(size)))
                except Exception:
                    f = None
        self.cache[key] = f
        return f

    def measure(self, text, family, size, bold=False, ea=None):
        """按混排测宽：ASCII 用 latin 字体，CJK 用 ea 字体。

        不能拿 latin 字体量中文 —— Times New Roman 没有汉字字形，
        getlength 返回替代宽度，行宽算小，断行全错。同理也不能拿
        中文字体量英文，会把字母当全角处理。
        """
        if not text:
            return 0.0
        total = 0.0
        for ch in text:
            if ord(ch) < 128:
                fam = family if (family or "").lower() in LATIN_FONT_NAMES else "arial"
            else:
                fam = (ea or "simhei").lower()
                if fam not in FONT_FILES:
                    fam = "simhei"
            f = self._load(fam, bold, size)
            total += f.getlength(ch) if f else size * (0.5 if ord(ch) < 128 else 1.0)
        return total


MEASURER = Measurer()


def split_lines(runs, avail_first, avail_rest):
    """runs: [(text, style)]；返回若干行，每行是 [(text, style)]。"""
    lines, cur = [], []
    cur_w = 0.0
    limit = avail_first
    for text, st in runs:
        size = st["_size"]
        fam = st["_latin"]
        bold = st["_bold"]
        i = 0
        while i < len(text):
            ch = text[i]
            w = MEASURER.measure(ch, fam, size, bold)
            if cur and cur_w + w > limit:
                if ch in NO_LINE_START and len(cur) and sum(len(t) for t, _ in cur) > 1:
                    cur.append((ch, st))
                    lines.append(cur)
                    cur, cur_w = [], 0.0
                    limit = avail_rest
                    i += 1
                    continue
                last_text = cur[-1][0]
                if last_text and last_text[-1] in NO_LINE_END and len(last_text) > 1:
                    carry = last_text[-1]
                    cur[-1] = (last_text[:-1], cur[-1][1])
                    lines.append(cur)
                    cur = [(carry, st)]
                    cur_w = MEASURER.measure(carry, fam, size, bold)
                    limit = avail_rest
                    continue
                lines.append(cur)
                cur, cur_w = [], 0.0
                limit = avail_rest
                continue
            if cur and cur[-1][1] is st:
                cur[-1] = (cur[-1][0] + ch, st)
            else:
                cur.append((ch, st))
            cur_w += w
            i += 1
    if cur:
        lines.append(cur)
    return lines or [[]]


# ============================================================
# 文本块
# ============================================================
def collect_runs(el, engine, base_style, out):
    """把元素内部的 inline 内容拆成 run 序列。"""
    if el.text:
        out.append(("t", el.text, base_style))
    for child in el:
        tag = (child.tag or "").lower() if isinstance(child.tag, str) else ""
        if tag == "br":
            out.append(("br", "", base_style))
        elif tag in ("sub", "sup"):
            # 上下标单独标记，后续可转成 OMML 的行内公式或降级为基线偏移
            cs = engine.style_of(child, base_style)
            txt = "".join(child.itertext())
            if txt:
                out.append((tag, txt, cs))
        elif tag in INLINE_TAGS:
            cs = engine.style_of(child, base_style)
            collect_runs(child, engine, cs, out)
            # display:inline-block + 固定宽度 -> 占位宽
            ds = engine.decls_for(child)
            if ("inline-block" in str(ds.get("display", ""))
                    and num(ds.get("width"), None)):
                gap_w = px(ds.get("width"))
                # 字号要取继承后的实际值，否则空格数会按 16px 算少
                gap_size = 16.0
                try:
                    gap_size = finalize_style(base_style)["_size"]
                except Exception:
                    pass
                out.append(("gap", "", {"_forced_w": gap_w,
                                        "_usage": "symbol",
                                        "_size": gap_size,
                                        "_latin": "Arial", "_ea": "SimHei",
                                        "_bold": False,
                                        "_color": parse_color(base_style.get("color"))
                                        or RGBColor(0, 0, 0),
                                        "_italic": False, "_spacing": 0,
                                        "_line": None, "_align": "left"}))
        elif tag in BLOCK_TEXT_TAGS:
            cs = engine.style_of(child, base_style)
            out.append(("p", "", cs))       # 段落边界
            collect_runs(child, engine, cs, out)
            out.append(("p", "", cs))
        else:
            cs = engine.style_of(child, base_style)
            collect_runs(child, engine, cs, out)
        if child.tail:
            out.append(("t", child.tail, base_style))


def finalize_style(st):
    fam_raw = (st.get("font-family") or "").strip()
    fams = [f.strip(" '\"\t") for f in fam_raw.split(",") if f.strip(" '\"\t")]
    latin = ea = None
    for f in fams:
        low = f.lower()
        if latin is None and (low in LATIN_FONT_NAMES):
            latin = f
        if ea is None and (low in CJK_FONT_NAMES or (low in FONT_FILES
                                                   and low in CJK_FONT_NAMES)):
            ea = f
    if latin is None:
        latin = "Arial"
    if ea is None:
        for f in fams:
            if f.lower() in FONT_FILES:
                ea = None
                break
        ea = "SimHei"
    size = px(st.get("font-size"), 16)
    weight = str(st.get("font-weight") or "normal").lower()
    bold = weight in ("bold", "bolder") or (weight.isdigit() and int(weight) >= 600)
    color = parse_color(st.get("color")) or RGBColor(0, 0, 0)
    ls = st.get("line-height")
    lh = None
    if ls:
        v = num(ls, None)
        lh = v if v is not None else None
        if lh is not None and lh < 4:      # 无单位倍数
            lh = lh * size
    return {
        "_size": size, "_latin": latin, "_ea": ea, "_bold": bold,
        "_color": color, "_line": lh, "_align": (st.get("text-align") or "left"),
        "_italic": "italic" in str(st.get("font-style") or ""),
        "_spacing": px(st.get("letter-spacing"), 0),
    }


# ============================================================
# 行内公式（OMML）
# ============================================================
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
A14 = "http://schemas.microsoft.com/office/drawing/2010/main"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
XMLSP = "http://www.w3.org/XML/1998/namespace"
etree.register_namespace("a14", A14)
etree.register_namespace("m", M_NS)


def _mq(tag):
    return "{%s}%s" % (M_NS, tag)


def _mr(text, sz=1650, color="333333", plain=False, italic=False):
    r = etree.SubElement(etree.Element("dummy"), _mq("r"))
    r.getparent().remove(r) if False else None
    return r


def build_math_para(parent_para, segs, sz=1650, color="333333"):
    """把 [(kind, text), ...] 写成一个行内 OMML 公式。

    kind 取值：'i' 斜体变量、't' 正体、'sub' 下标、'sup' 上标、'subsup' 上下标。
    segs 里连续的正体/斜体合并成 m:r，保证不破坏公式结构。
    parent_para 是 pptx 的 <a:p> 元素，公式以 a14:m 直接挂在段落里（行内）。
    """
    m = etree.SubElement(parent_para, "{%s}m" % A14)
    om = etree.SubElement(m, _mq("oMath"))

    def add_run(txt, style_plain, style_italic=False):
        r = etree.SubElement(om, _mq("r"))
        if style_plain or style_italic:
            rPr = etree.SubElement(r, _mq("rPr"))
            etree.SubElement(rPr, _mq("sty")).set(_mq("val"), "p" if style_plain else "i")
        arPr = etree.SubElement(r, qn("a:rPr"))
        arPr.set("lang", "en-US")
        arPr.set("sz", str(int(sz)))
        if style_italic:
            arPr.set("i", "1")
        fill = etree.SubElement(arPr, qn("a:solidFill"))
        etree.SubElement(fill, qn("a:srgbClr")).set("val", str(color).upper())
        t = etree.SubElement(r, _mq("t"))
        t.text = txt
        t.set("{%s}space" % XMLSP, "preserve")

    def add_script(kind, base, sub, sup):
        tag = {"sub": "sSub", "sup": "sSup", "subsup": "sSubSup"}[kind]
        node = etree.SubElement(om, _mq(tag))
        # 基
        e = etree.SubElement(node, _mq("e"))
        _run_into(e, base, italic=True)
        if kind in ("sub", "subsup"):
            sb = etree.SubElement(node, _mq("sub"))
            _run_into(sb, sub, italic=False, plain=True)
        if kind in ("sup", "subsup"):
            sp = etree.SubElement(node, _mq("sup"))
            _run_into(sp, sup, italic=False, plain=True)

    def _run_into(parent, txt, italic=False, plain=True):
        r = etree.SubElement(parent, _mq("r"))
        if italic or plain:
            rPr = etree.SubElement(r, _mq("rPr"))
            etree.SubElement(rPr, _mq("sty")).set(_mq("val"), "i" if italic else "p")
        arPr = etree.SubElement(r, qn("a:rPr"))
        arPr.set("lang", "en-US")
        arPr.set("sz", str(int(sz)))
        if italic:
            arPr.set("i", "1")
        fill = etree.SubElement(arPr, qn("a:solidFill"))
        etree.SubElement(fill, qn("a:srgbClr")).set("val", str(color).upper())
        t = etree.SubElement(r, _mq("t"))
        t.text = txt
        t.set("{%s}space" % XMLSP, "preserve")

    for seg in segs:
        kind = seg[0]
        if kind == "sub":
            add_script("sub", seg[1], seg[2], "")
        elif kind == "sup":
            # segs 约定为 ("sup", 基, "", 上标)，上标在 seg[3]；
            # 此处原先误取 seg[2]，导致上标永远为空。
            add_script("sup", seg[1], "", seg[3] if len(seg) > 3 else "")
        elif kind == "subsup":
            add_script("subsup", seg[1], seg[2], seg[3])
        elif kind == "i":
            add_run(seg[1], False, True)
        else:
            add_run(seg[1], True, False)


ALIGN_MAP = {"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER,
             "right": PP_ALIGN.RIGHT, "justify": PP_ALIGN.JUSTIFY,
             "start": PP_ALIGN.LEFT, "end": PP_ALIGN.RIGHT}


def apply_font(run, fs, text=None):
    if text is not None:
        run.text = text
    f = run.font
    f.size = Pt(fs["_size"] * 0.75)
    f.bold = fs["_bold"]
    f.italic = fs["_italic"]
    f.color.rgb = fs["_color"]
    f.name = fs["_latin"]
    rPr = run._r.get_or_add_rPr()
    ea = rPr.find(qn("a:ea"))
    if ea is None:
        ea = etree.SubElement(rPr, qn("a:ea"))
    ea.set("typeface", fs["_ea"])
    cs = rPr.find(qn("a:cs"))
    if cs is None:
        cs = etree.SubElement(rPr, qn("a:cs"))
    cs.set("typeface", fs["_latin"])
    if fs["_spacing"]:
        rPr.set("spc", str(int(fs["_spacing"] * 75)))


def plain_text(el):
    return re.sub(r"\s+", "", "".join(el.itertext())) if el is not None else ""


# ============================================================
# 形状工具
# ============================================================
def kill_shadow(shape):
    try:
        shape.shadow.inherit = False
    except Exception:
        pass


def set_shadow(shape, decl):
    """CSS box-shadow: 0 2px 9px rgba(0,0,0,.30)"""
    m = re.search(r"(-?[\d.]+)px\s+(-?[\d.]+)px\s+([\d.]+)px"
                  r"(?:\s+(-?[\d.]+)px)?\s*(rgba?\([^)]+\)|#[0-9a-fA-F]{3,8})?", decl)
    if not m:
        return
    dx, dy, blur = float(m.group(1)), float(m.group(2)), float(m.group(3))
    cstr = m.group(5) or "rgba(0,0,0,.3)"
    cm = re.search(r"rgba?\(([^)]+)\)", cstr)
    alpha = 30
    if cm:
        ps = [p.strip() for p in re.split(r"[,\s/]+", cm.group(1)) if p.strip()]
        alpha = int(float(ps[3]) * 100) if len(ps) > 3 else 100
    spPr = shape._element.spPr
    for e in spPr.findall(qn("a:effectLst")):
        spPr.remove(e)
    eff = etree.SubElement(spPr, qn("a:effectLst"))
    sh = etree.SubElement(eff, qn("a:outerShdw"))
    sh.set("blurRad", str(int(blur * PX_EMU / 2)))
    sh.set("dist", str(int((dx * dx + dy * dy) ** 0.5 * PX_EMU)))
    import math
    sh.set("dir", str(int((math.degrees(math.atan2(dx, -dy)) % 360) * 60000)))
    sh.set("algn", "ctr")
    sh.set("rotWithShape", "0")
    clr = etree.SubElement(sh, qn("a:srgbClr"))
    clr.set("val", "000000")
    etree.SubElement(clr, qn("a:alpha")).set("val", str(int(alpha * 1000)))


SIDE_KEYS = {"L": "border-left", "R": "border-right",
             "T": "border-top", "B": "border-bottom"}


def parse_border_value(v):
    m = re.match(r"\s*([\d.]+)px\s+(\w+)\s+(.+)$", v)
    if not m:
        return None
    w = float(m.group(1))
    if w <= 0:
        return None
    color = parse_color(m.group(3)) or RGBColor(0, 0, 0)
    return (w, color)


def border_spec(st):
    """整圈边框：只有写了 border 简写或四边一致时返回。

    单边样式（border-left 之类）不能整体画成矩形描边，否则四边都被描上。
    """
    for key in ("border", "border-top"):
        v = st.get(key)
        if not v:
            continue
        spec = parse_border_value(v)
        if spec is None:
            return None
        # border-top 只在四边都没单独声明时代表整圈（兼容旧写法）
        if key == "border-top" and any(st.get(k) for k in SIDE_KEYS.values()):
            return None
        return spec
    return None


def side_borders(st):
    """返回 {L/R/T/B: (w, color)}，只含单独声明过的边。"""
    if st.get("border"):
        return {}
    out = {}
    for side, key in SIDE_KEYS.items():
        v = st.get(key)
        if not v:
            continue
        spec = parse_border_value(v)
        if spec:
            out[side] = spec
    return out


# ============================================================
# 主转换器
# ============================================================
class Converter:
    def __init__(self, args):
        self.args = args
        self.report = []
        self.stats = {"shape": 0, "text": 0, "pic": 0, "table": 0, "formula": 0}
        # 几何记录：供 verify_geometry.py 比对"期望位置"与"pptx 实际位置"
        self.geom = []
        self.geom_enabled = bool(getattr(args, "dump_geometry", None))

    def record(self, ctx, kind, left, top, w, h, text="", fill=None):
        if not self.geom_enabled:
            return
        self.geom.append({
            "page": ctx.get("page", 0),
            "kind": kind,
            "left": round(left, 2), "top": round(top, 2),
            "width": round(w, 2), "height": round(h, 2),
            "text": text[:24],
            "fill": ("%02X%02X%02X" % (fill[0], fill[1], fill[2])) if fill else None,
        })

    # ---------- 准备工作 ----------
    def load(self):
        with open(self.args.html, "rb") as f:
            raw = f.read()
        doc = LH.fromstring(raw.decode("utf-8", "replace"))
        self.doc = doc
        base_dir = os.path.dirname(os.path.abspath(self.args.html))
        self.base_dir = base_dir

        css_chunks = [el.text_content() for el in doc.iter("style")]
        css = "\n".join(css_chunks)
        rules = parse_stylesheet(css, {}, origin=1)
        vm = compute_var_map(rules)
        rules = parse_stylesheet(css, vm, origin=1)
        self.engine = StyleEngine(rules)

        # 画布尺寸
        if self.args.viewport:
            w, h = self.args.viewport.lower().split("x")
            self.vw, self.vh = float(w), float(h)
        else:
            vp = doc.get_element_by_id("viewport") if hasattr(doc, "get_element_by_id") else None
            if vp is None:
                cands = doc.xpath("//*[@id='viewport']")
                vp = cands[0] if cands else None
            st = self.engine.decls_for(vp) if vp is not None else {}
            self.vw = px(st.get("width"), DEFAULT_W)
            self.vh = px(st.get("height"), DEFAULT_H)
        self.report.append("canvas %gx%g" % (self.vw, self.vh))

        # 页面容器
        sels = self.args.select.split(",")
        slides = []
        for sel in sels:
            sel = sel.strip()
            if not sel:
                continue
            for el in self._select_simple([sel]):
                if el not in slides:
                    slides.append(el)
        if not slides:
            slides = self._select_simple(sels)
        self.slides = slides
        self.report.append("slides found %d" % len(slides))
        return self

    def _select_simple(self, sels):
        """不依赖 cssselect：支持 .cls / #id / tag / tag.cls / [attr=x]"""
        out = []
        for sel in sels:
            sel = sel.strip().rstrip(",")
            if not sel:
                continue
            cls_req = re.findall(r"\.([\w-]+)", sel)
            id_req = re.search(r"#([\w-]+)", sel)
            attr_req = re.search(r"\[([\w-]+)=['\"]?([^'\"\]]+)", sel)
            tag_req = re.match(r"^([a-zA-Z][\w-]*)", sel)
            for el in self.doc.iter():
                if not isinstance(el.tag, str):
                    continue
                if el in out:
                    continue
                if tag_req and el.tag.lower() != tag_req.group(1).lower():
                    continue
                if id_req and el.get("id") != id_req.group(1):
                    continue
                if attr_req and el.get(attr_req.group(1)) != attr_req.group(2):
                    continue
                classes = (el.get("class") or "").split()
                if any(c not in classes for c in cls_req):
                    continue
                out.append(el)
        return out

    def is_skipped(self, el):
        tag = (el.tag or "").lower() if isinstance(el.tag, str) else ""
        if tag in SKIP_TAGS:
            return True
        for sel in self.args.skip:
            sel = sel.strip()
            if not sel:
                continue
            if sel.startswith("#") and el.get("id") == sel[1:]:
                return True
            if sel.startswith(".") and sel[1:] in (el.get("class") or "").split():
                return True
            if sel.startswith("[") and re.match(r"\[([\w-]+)=['\"]?([^'\"]+)", sel):
                m = re.match(r"\[([\w-]+)=['\"]?([^'\"]+)", sel)
                if el.get(m.group(1)) == m.group(2):
                    return True
        return False

    # ---------- 渲染 ----------
    def build(self):
        prs = Presentation()
        prs.slide_width = emu(self.vw)
        prs.slide_height = emu(self.vh)
        blank = prs.slide_layouts[6]
        # 浏览器里 body/html 上的 font-family、color 会一路继承给所有子元素，
        # 而选择器匹配只作用于元素本身，所以要手工把根样式算出来当父样式
        root_style = {}
        for tag in ("html", "body"):
            for el in self.doc.iter(tag):
                root_style = self.engine.style_of(el, root_style)
                break

        for si, sel in enumerate(self.slides):
            s = prs.slides.add_slide(blank)
            st = self.engine.style_of(sel, root_style)
            bg = st.get("_bg")
            if bg is None or self.args.no_omit_background:
                body_st = self.engine.style_of(self.doc.body, {}) if self.doc.body is not None else {}
                bg = bg or body_st.get("_bg") or self.engine.decls_for(self.doc.body).get("background-color")
            if bg is not None:
                s.background.fill.solid()
                s.background.fill.fore_color.rgb = bg
            else:
                s.background.fill.solid()
                s.background.fill.fore_color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
            pages = getattr(self, "page_numbers", None) or list(range(1, len(self.slides) + 1))
            ctx = {"slide": s, "page": pages[si], "ox": 0.0, "oy": 0.0, "bg": bg}
            for child in sel:
                if isinstance(child.tag, str):
                    self.render(child, st, ctx)
        self.prs = prs
        return self

    def render(self, el, parent_style, ctx):
        if not isinstance(el.tag, str) or self.is_skipped(el):
            return
        tag = el.tag.lower()
        st = self.engine.style_of(el, parent_style)

        if (st.get("display") or "").lower() == "none":
            return
        if (st.get("visibility") or "").lower() == "hidden":
            return

        left, top, w, h = self.geometry(el, st, parent_style)

        # 嵌套绝对定位：子元素的 left/top 是相对最近的定位祖先，
        # 这里把父级偏移累加上去，否则卡片这类嵌套块会全部塌到页面左上角。
        if (st.get("position") or "").lower() in ("absolute", "fixed"):
            left += ctx.get("ox", 0.0)
            top += ctx.get("oy", 0.0)
            child_ctx = dict(ctx, ox=left, oy=top)
        else:
            child_ctx = ctx

        if tag == "img":
            self.emit_image(el, st, left, top, w, h, ctx)
            return
        if tag == "table":
            self.emit_table(el, st, left, top, w, ctx)
            return
        if tag == "br" or tag == "hr":
            if tag == "hr":
                self.emit_rect(left, top, w or 1, h or max(1, px(st.get("border-top-width"), 1)),
                               st.get("background-color") or st.get("border-top-color") or "#ccc",
                               None, 0, ctx)
            return

        if self.is_text_block(el):
            self.emit_text_block(el, st, left, top, w, h, ctx)
            return

        # 纯色块
        bg = st.get("_bg")
        bd = border_spec(st)
        if bg is not None or bd is not None:
            radius = px(st.get("border-radius"), 0)
            self.emit_rect(left, top, w, h, bg, bd, radius, ctx, st=st, text_el=None)
        # 单边边框（如 border-left:5px solid）：用细条单独画，避免四边都被描上
        for side, (bw, bcolor) in side_borders(st).items():
            if side == "L":
                self.emit_rect(left, top, bw, h, bcolor, None, 0, ctx)
            elif side == "R":
                self.emit_rect(left + w - bw, top, bw, h, bcolor, None, 0, ctx)
            elif side == "T":
                self.emit_rect(left, top, w, bw, bcolor, None, 0, ctx)
            else:
                self.emit_rect(left, top + h - bw, w, bw, bcolor, None, 0, ctx)

        for child in el:
            if isinstance(child.tag, str):
                self.render(child, st, child_ctx)

    def geometry(self, el, st, parent_style):
        vw, vh = self.vw, self.vh
        left = num(st.get("left"), None)
        top = num(st.get("top"), None)
        w = num(st.get("width"), None)
        h = num(st.get("height"), None)
        if left is None:
            left = 0.0
        if top is None:
            top = 0.0
        if w is None:
            w = max(vw - left, 10.0)
        if h is None:
            h = 0.0
        return left, top, w, h

    def is_text_block(self, el):
        """元素内没有定位子元素、图片或表格，且自身有文字 -> 当作一个文本块。"""
        has_text = bool(plain_text(el))
        if not has_text:
            return False
        for d in el.iterdescendants():
            if not isinstance(d.tag, str):
                continue
            t = d.tag.lower()
            if t in ("img", "table"):
                return False
            style = d.get("style") or ""
            cls = d.get("class") or ""
            if re.search(r"position\s*:\s*(absolute|fixed)", style):
                return False
            # 通过 CSS 类设定的定位也要判断
            ds = self.engine.decls_for(d)
            if (ds.get("position") or "").lower() in ("absolute", "fixed"):
                return False
            if ds.get("float"):
                return False
        return True

    @staticmethod
    def nowrap(st):
        """white-space:nowrap —— 浏览器允许文字溢出容器，不折行。"""
        return "nowrap" in str(st.get("white-space") or "").lower()

    def emit_rect(self, l, t, w, h, fill, border, radius, ctx, st=None, text_el=None):
        is_round = radius and radius > 0.5
        shape_type = MSO_SHAPE.ROUNDED_RECTANGLE if is_round else MSO_SHAPE.RECTANGLE
        shape = ctx["slide"].shapes.add_shape(shape_type, emu(l), emu(t),
                                              emu(max(w, 0.5)), emu(max(h, 0.5)))
        kill_shadow(shape)
        if is_round:
            try:
                shape.adjustments[0] = min(0.5, radius / (min(w, h) / 2.0))
            except Exception:
                pass
        if fill is not None:
            shape.fill.solid()
            shape.fill.fore_color.rgb = fill
        else:
            shape.fill.background()
        if border:
            shape.line.color.rgb = border[1]
            shape.line.width = Pt(border[0] * 0.75)
        else:
            shape.line.fill.background()
        if st and st.get("box-shadow"):
            set_shadow(shape, st["box-shadow"])
        shape.text_frame.word_wrap = False
        self.stats["shape"] += 1
        self.record(ctx, "rect", l, t, w, h,
                    fill=(fill[0], fill[1], fill[2]) if fill is not None else None)
        return shape

    def emit_image(self, el, st, l, t, w, h, ctx):
        src = el.get("src")
        if not src:
            return
        if src.startswith("data:"):
            import base64
            import io
            head, _, b64 = src.partition(",")
            ext = "png"
            m = re.search(r"image/(\w+)", head)
            if m:
                ext = m.group(1)
            data = base64.b64decode(b64)
            ctx["slide"].shapes.add_picture(io.BytesIO(data), emu(l), emu(t),
                                            emu(w) if w else None,
                                            emu(h) if h else None)
        else:
            path = os.path.normpath(os.path.join(self.base_dir, src.split("?")[0]))
            if not os.path.exists(path):
                self.report.append("MISSING image %s" % src)
                return
            iw, ih = 1, 1
            if Image is not None:
                try:
                    with Image.open(path) as im:
                        iw, ih = im.size
                except Exception:
                    pass
            kw = {}
            p_l, p_t = l, t
            if w and h:
                fit = (st.get("object-fit") or "").lower()
                if "contain" in fit:
                    # object-fit:contain —— 保持原始比例缩放后居中放进框内。
                    # 不处理会让扁画布（四周留白的 logo）被拉成椭圆。
                    scale = min(w / iw, h / ih)
                    dw, dh = iw * scale, ih * scale
                    p_l = l + (w - dw) / 2.0
                    p_t = t + (h - dh) / 2.0
                    kw = {"width": emu(dw), "height": emu(dh)}
                elif "cover" in fit:
                    # cover —— 填满框，超出部分裁掉。pptx 无裁剪，按框尺寸放并记警告
                    kw = {"width": emu(w), "height": emu(h)}
                    self.report.append("object-fit:cover 无裁剪支持 %s" % src)
                else:
                    kw = {"width": emu(w), "height": emu(h)}
            elif w:
                kw = {"width": emu(w), "height": emu(w * ih / iw)}
            elif h:
                kw = {"height": emu(h), "width": emu(h * iw / ih)}
            ctx["slide"].shapes.add_picture(path, emu(p_l), emu(p_t), **kw)
        self.stats["pic"] += 1
        self.report.append("img %s @%g,%g %gx%g" % (os.path.basename(src), l, t, w, h))
        # 期望值取"框"而非图片实际落位：框由 HTML 坐标决定，图片在框内如何
        # 对齐属于渲染细节，用框做基准才能校验出真正的错位
        self.record(ctx, "pic", l, t, w, h, text=os.path.basename(src))

    # ---------- 文本块渲染 ----------
    def natural_width(self, paras):
        """段落集合的单行自然宽度（含左边距）。"""
        widest = 0.0
        for info, runs in paras:
            w = info.get("_marL", 0.0)
            for kind, text, s in runs:
                if kind in ("br", "before"):
                    if kind == "before":
                        w += s.get("_width") or 0
                    continue
                fs = s if "_size" in s else finalize_style(s)
                w += MEASURER.measure(text, fs["_latin"], fs["_size"], fs["_bold"], fs.get("_ea"))
                w += (fs.get("_spacing") or 0) * len(text)
            widest = max(widest, w)
        return widest

    def emit_text_block(self, el, st, l, t, w, h, ctx):
        pad_l = box_side(st, "left")
        pad_r = box_side(st, "right")
        pad_t = box_side(st, "top")
        pad_b = box_side(st, "bottom")

        width_auto = num(st.get("width"), None) is None
        height_auto = h <= 0
        nowrap = self.nowrap(st)

        # width 未写 / max-content / fit-content：原意是"不折行"，
        # 这里按实际文字自然宽度开框，避免折行
        inner_w = max(w - pad_l - pad_r, 10)
        paras = self.collect_paragraphs(el, st)
        if nowrap:
            inner_w = max(self.natural_width(paras), inner_w)
            w = max(w, inner_w + pad_l + pad_r)
        elif width_auto:
            inner_w = max(self.vw - l - pad_l - pad_r, 10)
            w = inner_w + pad_l + pad_r

        bg = st.get("_bg")
        bd = border_spec(st)
        side_bd = side_borders(st)
        radius = px(st.get("border-radius"), 0)
        box = None
        if (bg is not None or bd is not None) and not height_auto:
            box = self.emit_rect(l, t, w, h, bg, bd, radius, ctx, st=st)

        # 段落排版，拿到总高
        total_h = 0.0
        laid = []
        for info, runs in paras:
            laid.append((info, runs))
            total_h += self.measure_paragraph(info, runs, inner_w)

        if height_auto:
            # 行高按 PIL 实测，PowerPoint 实际行距略大，留 8% 余量避免被判溢出
            h = max(total_h * 1.08, 10)
            if bg is not None or bd is not None:
                box = self.emit_rect(l, t, w, h, bg, bd, radius, ctx, st=st)

        if box is not None:
            for side, (bw, bcolor) in side_bd.items():
                if side == "L":
                    self.emit_rect(l, t, bw, h, bcolor, None, 0, ctx)
                elif side == "R":
                    self.emit_rect(l + w - bw, t, bw, h, bcolor, None, 0, ctx)
                elif side == "T":
                    self.emit_rect(l, t, w, bw, bcolor, None, 0, ctx)
                else:
                    self.emit_rect(l, t + h - bw, w, bw, bcolor, None, 0, ctx)

        if box is not None:
            tb = box
        else:
            al = (st.get("text-align") or "").lower()
            dl = (st.get("display") or "").lower()
            jc = (st.get("justify-content") or "").lower()
            centered = al in ("center", "middle") or ("flex" in dl and jc in ("center", "flex-center"))
            # 预断行模式下已关闭自动换行，PowerPoint 不会再折，
            # 文本框保持原始宽度即可（放宽反而会盖住相邻元素）
            need = inner_w
            sx = l + pad_l
            tb = ctx["slide"].shapes.add_textbox(emu(sx), emu(t + pad_t),
                                                 emu(need), emu(max(h, 10)))
            self.stats["text"] += 1
            self.record(ctx, "text", sx, t + pad_t, need, max(h, 10),
                        text=plain_text(el))

        tf = tb.text_frame
        tf.word_wrap = bool(self.args.auto_wrap)
        tf.auto_size = MSO_AUTO_SIZE.NONE
        # 两种情形都要留内边距：文本框情形靠 margin 缩进，
        # 带底色的 box 情形把 padding 交给 margin，否则文字会贴在边线上。
        tf.margin_left = emu(pad_l)
        tf.margin_right = emu(pad_r)
        tf.margin_top = emu(pad_t)
        tf.margin_bottom = emu(pad_b)

        disp = (st.get("display") or "").lower()
        jc = (st.get("justify-content") or "").lower()
        ai = (st.get("align-items") or "").lower()
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE if (
            "flex" in disp and ai in ("center", "middle")) else MSO_ANCHOR.TOP

        # 单行 + 行高等于高度：这是 CSS 常见的垂直居中写法（如目录胶囊）。
        # PowerPoint 的固定行距只往上堆，会让文字整体下沉，改居中锚点修正。
        if self.is_lineheight_centered(st, laid):
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            for info, _runs in laid:
                info["_line"] = info["_size"] * 1.15

        for pi, (info, runs) in enumerate(laid):
            if pi:
                tf.add_paragraph()
            p = tf.paragraphs[pi]
            if "flex" in disp and jc in ("center", "flex-center"):
                info["_align"] = "center"
            self.fill_paragraph(p, info, runs, inner_w)

        if not height_auto and total_h > h + 2:
            self.report.append("OVERFLOW page=%d text=%r need=%.0f box=%.0f"
                               % (ctx["page"], plain_text(el)[:16], total_h, h))
        self.report.append("text p%d %r %gx%g lines_h=%.0f%s"
                           % (ctx["page"], plain_text(el)[:20], w, h, total_h,
                              " autoW" if width_auto else ""))

    @staticmethod
    def is_lineheight_centered(st, laid):
        """判断是否为「line-height 撑高实现垂直居中」的单行元素。"""
        if len(laid) != 1:
            return False
        h = num(st.get("height"), None)
        lh = num(st.get("line-height"), None)
        if h is None or lh is None:
            return False
        return abs(h - lh) <= 2 and h <= 90

    def widest_line(self, laid, width):
        """预断行后最宽一行的实测宽度。"""
        widest = 0.0
        for info, runs in laid:
            mar_l = info["_marL"]
            indent = info["_indent"]
            avail_rest = max(width - mar_l, 20)
            avail_first = max(width - mar_l - indent, 20)
            flat = self.flat_runs(runs)
            for line in self.layout_lines(flat, avail_first, avail_rest):
                w = 0.0
                for text, fs, isp in line:
                    w += MEASURER.measure(text, fs["_latin"], fs["_size"], fs["_bold"], fs.get("_ea"))
                widest = max(widest, w + mar_l)
        return widest

    def measure_paragraph(self, info, runs, width):
        mar_l = info["_marL"]
        indent = info["_indent"]
        avail_rest = max(width - mar_l, 20)
        avail_first = max(width - mar_l - indent, 20)
        flat = self.flat_runs(runs)
        lines = self.layout_lines(flat, avail_first, avail_rest)
        lh = info["_line"] or (info["_size"] * 1.35)
        info["_block_h"] = len(lines) * lh + info["_before"] + info["_after"]
        return info["_block_h"]

    def flat_runs(self, runs):
        flat = []
        for kind, text, s in runs:
            if kind in ("sub", "sup"):
                fs = s if "_size" in s else finalize_style(s)
                small = dict(fs)
                small["_size"] = fs["_size"] * 0.7
                bl = -0.25 if kind == "sub" else 0.33
                flat.append((text, small, False, False, bl))
                continue
            if kind == "before":
                flat.append((text, s, True, False))
                continue
            if kind == "gap":
                fs = s if "_size" in s else finalize_style(s)
                em = max(fs["_size"], 1.0)
                # 全角空格恰为 1em，用它折算占位宽度最准
                n = max(1, int(round((s.get("_forced_w") or em) / em)))
                flat.append(("　" * n, fs, False, False))
                continue
            if kind == "br":
                flat.append(("\n", s if "_size" in s else finalize_style(s), False, True))
                continue
            fs = s if "_size" in s else finalize_style(s)
            flat.append((text, fs, False, False))
        return flat

    def collect_paragraphs(self, el, st):
        """返回 [(段落样式, [(kind, text, 样式)])]"""
        blocks = []
        # 先看有没有块级子元素
        block_kids = [c for c in el if isinstance(c.tag, str)
                      and c.tag.lower() in BLOCK_TEXT_TAGS]

        if block_kids:
            # 元素自身的直接文本（在第一个块之前）也算一段
            if (el.text or "").strip():
                blocks.append((st, [("t", el.text, st)], el))
            for child in block_kids:
                cs = self.engine.style_of(child, st)
                blocks.append((cs, self.inline_runs(child, cs), child))
        else:
            blocks.append((st, self.inline_runs(el, st), el))

        result = []
        for pstyle_decl, raw, src_el in blocks:
            fs = finalize_style(pstyle_decl)
            runs = []
            # ::before 伪元素
            pre = self.pseudo_before(src_el, fs)
            if pre:
                runs.append(pre)
            for kind, text, s in raw:
                if kind == "t" and text:
                    runs.append(("t", text, s))
                elif kind == "br":
                    runs.append(("br", "", s))
                elif kind == "gap":
                    # inline-block 占位块（如 .mk 的 26px）必须保留，
                    # 否则符号会和正文贴在一起，与 HTML 里的观感差很多
                    runs.append(("gap", "", s))
                elif kind in ("sub", "sup") and text:
                    runs.append((kind, text, s))
            if not runs:
                runs = [("t", "", pstyle_decl)]
            lh = fs["_line"] or (fs["_size"] * 1.35)
            mar_l = box_side(pstyle_decl, "left") + box_side(pstyle_decl, "left", "margin")
            indent = px(pstyle_decl.get("text-indent"), 0)
            margin_top = box_side(pstyle_decl, "top", "margin")
            margin_bot = box_side(pstyle_decl, "bottom", "margin")
            info = dict(fs)
            info["_nowrap"] = self.nowrap(pstyle_decl)
            info["_marL"] = mar_l
            info["_indent"] = indent
            info["_before"] = margin_top
            info["_after"] = margin_bot
            info["_block_h"] = 0
            result.append((info, runs))
        return result

    def pseudo_before(self, el, fs):
        """取元素自身 ::before 的 content 作为前缀 run。"""
        if el is None:
            return None
        decls = self.engine.decls_for(el, "before")
        content = decls.get("content")
        if not content:
            return None
        m = re.match(r"""^['"](.*)['"]$""", content.strip())
        if not m:
            return None
        text = m.group(1)
        if not text or text in ("none", "normal"):
            return None
        width = px(decls.get("width"), 0)
        pfs = dict(fs)
        if decls.get("font-size"):
            pfs["_size"] = px(decls.get("font-size"), fs["_size"])
        if decls.get("font-family"):
            pfs = finalize_style(dict(decls, _size=None) if False else
                                 {**{k: v for k, v in decls.items()},
                                  "font-size": "%spx" % pfs["_size"]})
        return ("before", text, {"_width": width,
                                 "_size": pfs["_size"],
                                 "_latin": pfs["_latin"], "_ea": pfs["_ea"],
                                 "_bold": ("bold" in str(decls.get("font-weight", ""))),
                                 "_color": parse_color(decls.get("color")) or fs["_color"],
                                 "_italic": False, "_spacing": 0})

    def inline_runs(self, el, st):
        out = []
        collect_runs(el, self.engine, st, out)
        return [(k, t, s) for k, t, s in out if not (k == "p")]

    @staticmethod
    def _br(p, force=False):
        """插入段内换行，跳过重复的 <a:br/>（否则会多出一个空行）。"""
        last = p._p[-1] if len(p._p) else None
        if not force and last is not None and last.tag == qn("a:br"):
            return
        p.add_line_break()

    def fill_paragraph(self, p, info, runs, width):
        mar_l = info["_marL"]
        indent = info["_indent"]

        # 写进段落：文字整段交给 PowerPoint 自动折行，保证用户改字后不会错位
        pPr = p._p.get_or_add_pPr()
        pPr.set("marL", str(int(emu(mar_l))))
        pPr.set("indent", str(int(emu(indent))))
        p.alignment = ALIGN_MAP.get((info.get("_align") or "left").lower(), PP_ALIGN.LEFT)
        lh = info["_line"] or (info["_size"] * 1.35)
        p.line_spacing = Pt(lh * 0.75)
        if info["_before"]:
            p.space_before = Pt(info["_before"] * 0.75)
        if info["_after"]:
            p.space_after = Pt(info["_after"] * 0.75)

        # 注：行内 OMML 公式实测会把上下标与基字拆散（L 与 reco 分属
        # 文字流与公式区），效果不如 baseline 方案，故默认关闭。
        # 需要时可打开下面分支，或把整个公式单独成段。
        if getattr(self.args, "inline_math", False):
            if any(k in ("sub", "sup") for k, _t, _s in runs):
                if self.emit_math_paragraph(p, info, runs, width):
                    return

        if not self.args.auto_wrap:
            flat = self.flat_runs(runs)
            if info.get("_nowrap"):
                avail_first = avail_rest = 1e9      # nowrap 不折行
            else:
                avail_rest = max(width - mar_l, 20)
                avail_first = max(width - mar_l - indent, 20)
            for li, line in enumerate(self.layout_lines(flat, avail_first, avail_rest)):
                if li:
                    self._br(p)
                for seg in line:
                    text, fs, isp = seg[0], seg[1], seg[2]
                    baseline = seg[3] if len(seg) > 3 else None
                    r = p.add_run()
                    apply_font(r, fs, text)
                    if baseline:
                        r._r.get_or_add_rPr().set("baseline", str(int(baseline * 1000)))
            return

        # 默认：交给 PowerPoint 自动折行，用户改字后能自然重排
        prev_kind = None
        for kind, text, s in runs:
            if kind == "before":
                apply_font(p.add_run(), s, text)
                continue
            if kind == "br":
                self._br(p, force=True)
                continue
            if kind == "gap":
                # CSS 的 .mk 是固定宽度的 inline-block 占位，浏览器靠它把符号
                # 与正文隔开。pptx 没有块级间隔，按宽度折算全角空格。
                fs = s if "_size" in s else finalize_style(s)
                em = max(fs["_size"], 1.0)
                n = max(1, int(round((s.get("_forced_w") or em) / em)))
                apply_font(p.add_run(), fs, "　" * n)
                prev_kind = kind
                continue
            fs = s if "_size" in s else finalize_style(s)
            if kind in ("sub", "sup"):
                small = dict(fs)
                small["_size"] = fs["_size"] * 0.7
                r = p.add_run()
                apply_font(r, small, text)
                r._r.get_or_add_rPr().set(
                    "baseline", str(int((-0.25 if kind == "sub" else 0.33) * 1000)))
                prev_kind = kind
                continue
            apply_font(p.add_run(), fs, text)
            prev_kind = kind

    def emit_math_paragraph(self, p, info, runs, width):
        """把段落里的公式片段逐个转成行内 OMML，其余文字留在文字流。

        按中文字符边界切分：一段里可以有多条公式，每条各自成为独立的 m:oMath，
        中文说明夹在公式之间仍走文字流。短公式（X ∈ ℝ^N×M、μ_g）也同样转换，
        不再按长度或等号筛选。
        """
        if not any(k in ("sub", "sup") for k, _t, _s in runs):
            return False

        # info 已是 finalize 过的样式字典，再 finalize 一次会丢掉 _size 回落成
        # 16px，导致整段文字与公式一起缩小。已有 _size 就直接用。
        fs = info if "_size" in info else finalize_style(info)

        # 预处理：把基字从上下标前那个文字 run 的末尾切出来，独立成一个 run。
        # 否则基字留在文字流、公式区只剩上下标，PowerPoint 会把下标文字当基字。
        # 只切标识符片段，"MSE(X" 给出 "X"，"L"、"μ" 原样。
        pre = []
        for i, item in enumerate(runs):
            kind, text, st = item
            nxt = runs[i + 1][0] if i + 1 < len(runs) else None
            if kind == "t" and nxt in ("sub", "sup") and (text or "").strip():
                mt = re.search(r"[A-Za-z0-9Ͱ-Ͽ]+$", text)
                base = mt.group(0) if mt and len(mt.group(0)) <= 6 else text[-1]
                head = text[:len(text) - len(base)]
                if head:
                    pre.append(("t", head, st))
                pre.append(("t", base, st))
            else:
                pre.append(item)
        runs = pre

        # 切块：按中日韩字符与全角标点断开，连续的非中文 run 归为一块。
        # 块内含上下标就是公式，否则是普通文字。用 \u 转义写区间，避免
        # 字面量在编辑过程中被改写导致匹配失效。项目符号也一并断开，
        # 否则 "•" 会连同后面的公式被一起吞进 m:oMath。
        CJK_SPLIT = re.compile(r"([　-〿㐀-䶿一-鿿＀-･•➢]+)")
        CJK_ONLY = re.compile(r"^[　-〿㐀-䶿一-鿿＀-･•➢]+$")
        blocks, cur = [], []

        def close_block():
            if not cur:
                return
            has_script = any(r[0] in ("sub", "sup") for r in cur)
            blocks.append(("math" if has_script else "text", list(cur)))
            cur.clear()

        for item in runs:
            kind, text, st = item
            if kind in ("sub", "sup"):
                cur.append(item)
                continue
            if kind == "gap":
                # .mk 的固定宽度占位必须原样交给文字流，否则符号与正文贴在一起
                close_block()
                blocks.append(("text", [item]))
                continue
            for part in CJK_SPLIT.split(text or ""):
                if not part:
                    continue
                if CJK_ONLY.match(part):
                    close_block()
                    blocks.append(("text", [("t", part, st)]))
                else:
                    cur.append(("t", part, st))
        close_block()

        if not any(b[0] == "math" for b in blocks):
            return False

        def emit_text(seq):
            buf = []

            def flush():
                if buf:
                    r = p.add_run()
                    apply_font(r, fs, "".join(buf))
                    buf.clear()

            for kind, text, st in seq:
                if kind == "gap":
                    st2 = st if "_size" in st else finalize_style(st)
                    em = max(st2["_size"], 1.0)
                    n = max(1, int(round((st.get("_forced_w") or em) / em)))
                    buf.append("　" * n)
                elif kind == "t":
                    buf.append(text)
                elif kind in ("sub", "sup"):
                    # 公式块之外的上下标极少见，保底处理
                    flush()
                    small = dict(fs)
                    small["_size"] = fs["_size"] * 0.7
                    r = p.add_run()
                    apply_font(r, small, text)
                    r._r.get_or_add_rPr().set(
                        "baseline", str(int((-0.25 if kind == "sub" else 0.33) * 1000)))
            flush()

        for kind, payload in blocks:
            if kind == "text":
                emit_text(payload)
                continue

            # 组装公式片段：普通文字作为 't'，上下标连同其基字合并成 sub/subsup。
            # 基字取缓冲区末尾一个字符，其余文字先冲出——<sub> 的语义是"挂在前一个
            # 字符上"，不是自成一项。
            segs, buf = [], []

            def flush_buf(keep_last=False):
                if not buf:
                    return ""
                txt = "".join(buf)
                buf.clear()
                if keep_last and txt:
                    if len(txt) > 1:
                        segs.append(("t", txt[:-1]))
                    return txt[-1]
                segs.append(("t", txt))
                return ""

            for item in payload:
                kind2, text, _st = item
                if kind2 == "t":
                    buf.append(text)
                    continue
                base = flush_buf(keep_last=True)
                if kind2 == "sub":
                    segs.append(["sub", base, text, ""])
                elif segs and segs[-1][0] == "sub" and not segs[-1][3]:
                    segs[-1] = ["subsup", segs[-1][1], segs[-1][2], text]
                else:
                    segs.append(["sup", base, "", text])
            flush_buf()

            # 合并相邻文本片段：每个 m:r 之间 PowerPoint 会插数学间距，
            # 片段越碎间隙越多，合并后观感接近原公式
            merged = []
            for seg in segs:
                if seg[0] == "t" and merged and merged[-1][0] == "t":
                    merged[-1] = ("t", merged[-1][1] + seg[1])
                else:
                    merged.append(tuple(seg) if isinstance(seg, list) else seg)

            build_math_para(p._p, merged,
                            sz=int(fs["_size"] * 75), color="%02X%02X%02X" % (
                                fs["_color"][0], fs["_color"][1], fs["_color"][2]))

        return True

    def layout_lines(self, flat, avail_first, avail_rest):
        """flat: [(text, style, is_prefix, is_break)]

        每个元素可带第 5 项 baseline（下标 -0.25 / 上标 0.33）。
        返回 [[(text, style, is_prefix, baseline), ...], ...]。
        """
        avail_first *= WRAP_SAFETY
        avail_rest *= WRAP_SAFETY

        chars = []          # [(ch, style, is_prefix, baseline)]
        forces = []         # 硬换行位置（下标）
        for seg in flat:
            text, fs, isp = seg[0], seg[1], seg[2]
            is_break = seg[3] if len(seg) > 3 else False
            baseline = seg[4] if len(seg) > 4 else None
            if is_break:
                forces.append(len(chars))
                continue
            for ch in text:
                chars.append((ch, fs, isp, baseline))

        def width_of(ch, fs):
            return (MEASURER.measure(ch, fs["_latin"], fs["_size"], fs["_bold"],
                                     fs.get("_ea"))
                    + (fs.get("_spacing") or 0))

        lines, cur, cur_w = [], [], 0.0
        limit = avail_first
        i = 0
        n = len(chars)
        while i < n:
            if i in forces:
                if cur:
                    lines.append(cur)
                cur, cur_w, limit = [], 0.0, avail_rest
            ch, fs, isp, bl = chars[i]
            w = width_of(ch, fs)
            if cur and cur_w + w > limit:
                # 英文数字串内不拆：回退到串首，整串换行
                if (32 < ord(ch) < 127 and cur[-1][0] and 32 < ord(cur[-1][0]) < 127):
                    back = len(cur) - 1
                    while back > 0 and 32 < ord(cur[back - 1][0]) < 127:
                        back -= 1
                    carry = cur[back:]
                    head = cur[:back]
                    if head:
                        lines.append(head)
                        cur = list(carry)
                        cur_w = sum(width_of(c[0], c[1]) for c in carry)
                        limit = avail_rest
                        continue
                # 行首禁则：标点贴着上一行
                if ch in NO_LINE_START:
                    cur.append((ch, fs, isp, bl))
                    lines.append(cur)
                    cur, cur_w, limit = [], 0.0, avail_rest
                    i += 1
                    continue
                # 行尾禁则：左括号带到下一行
                if cur and cur[-1][0] in NO_LINE_END:
                    carry = cur.pop()
                    lines.append(cur)
                    cur = [carry]
                    cur_w = width_of(carry[0], carry[1])
                    limit = avail_rest
                    continue
                lines.append(cur)
                cur, cur_w, limit = [], 0.0, avail_rest
                continue
            cur.append((ch, fs, isp, bl))
            cur_w += w
            i += 1
            if i in forces:
                lines.append(cur)
                cur, cur_w, limit = [], 0.0, avail_rest

        if cur:
            lines.append(cur)

        out = []
        for line in lines:
            merged = []
            for ch, fs, isp, bl in line:
                if (merged and merged[-1][1] is fs and merged[-1][2] == isp
                        and merged[-1][3] == bl):
                    merged[-1] = (merged[-1][0] + ch, fs, isp, bl)
                else:
                    merged.append((ch, fs, isp, bl))
            out.append(merged)
        return out or [[]]

    # ---------- 表格 ----------
    def emit_table(self, el, st, l, t, w, ctx):
        self._tbl_parent_style = st
        rows = el.findall(".//tr")
        if not rows:
            return
        nrows = len(rows)
        ncols = 0
        grid = []
        for tr in rows:
            cells = [c for c in tr if isinstance(c.tag, str)
                     and c.tag.lower() in ("td", "th")]
            grid.append(cells)
            ncols = max(ncols, len(cells))
        if ncols == 0:
            return

        # 列宽：先看 colgroup
        widths = [None] * ncols
        cg = el.find(".//colgroup")
        if cg is not None:
            cols = [c for c in cg if isinstance(c.tag, str) and c.tag.lower() == "col"]
            for i, c in enumerate(cols[:ncols]):
                cst = self.engine.style_of(c, st)
                # 注意 num() 默认返回 0.0，未写宽度会被当成 0 宽列，
                # 必须显式传 None 才能区分"没写"和"宽度为 0"
                cw = num(cst.get("width"), None)
                if cw is not None:
                    widths[i] = cw
        table_w = w or sum(x for x in widths if x) or (self.vw - l)
        if any(x is None for x in widths):
            known = sum(x for x in widths if x)
            unknown = [i for i, x in enumerate(widths) if x is None]
            rest = max(table_w - known, 40)
            for i in unknown:
                widths[i] = rest / len(unknown)

        # 行高
        heights = []
        for cells in grid:
            hh = 0.0
            for c in cells:
                cst = self.engine.style_of(c, st)
                hh = max(hh, px(cst.get("height"), 0))
            heights.append(hh or 30.0)
        total_h = sum(heights)

        gf = ctx["slide"].shapes.add_table(nrows, ncols, emu(l), emu(t),
                                           emu(sum(widths)), emu(total_h))
        tbl = gf.table
        self.prep_table(gf)
        for i, cw in enumerate(widths):
            tbl.columns[i].width = emu(cw)
        for i, hh in enumerate(heights):
            tbl.rows[i].height = emu(hh)

        # 处理合并
        merged = {}
        for ri, cells in enumerate(grid):
            ci = 0
            for cell in cells:
                while (ri, ci) in merged:
                    ci += 1
                cst = self.engine.style_of(cell, st)
                cs = int(px(cst.get(""), 1) if False else num(cell.get("colspan"), 1) or 1)
                rs = num(cell.get("rowspan"), 1) or 1
                cs, rs = int(cs), int(rs)
                span = (cs > 1 or rs > 1)
                if span and ci + cs <= ncols and ri + rs <= nrows:
                    tbl.cell(ri, ci).merge(tbl.cell(ri + rs - 1, ci + cs - 1))
                    for r in range(ri, ri + rs):
                        for c in range(ci, ci + cs):
                            merged[(r, c)] = (ri, ci)
                self.fill_cell(tbl.cell(ri, ci), cell, cst,
                               ncols_total=span, colspan=cs)
                ci += cs
        self.stats["table"] += 1
        self.report.append("table p%d %dx%d at %g,%g w=%g h=%g"
                           % (ctx["page"], nrows, ncols, l, t, sum(widths), total_h))
        self.record(ctx, "table", l, t, sum(widths), total_h, text="%dx%d" % (nrows, ncols))

    def table_bg(self, el, cst):
        """表格条纹：CSS 里常见 tbody tr:nth-child(odd) 设底色，
        单元格自身没有 background，要往上找最近的 tr/thead。"""
        bg = cst.get("_bg")
        if bg is not None:
            return bg
        node = el
        for _ in range(4):
            node = node.getparent()
            if node is None:
                break
            tag = (node.tag or "").lower()
            if tag in ("tr", "thead", "tbody", "table"):
                st = self.engine.style_of(node, self._tbl_parent_style)
                if st.get("_bg") is not None:
                    return st.get("_bg")
            if tag == "table":
                break
        return None

    def fill_cell(self, cell, el, cst, ncols_total=0, colspan=1):
        fs = finalize_style(cst)
        bg = self.table_bg(el, cst)
        if bg is not None:
            cell.fill.solid()
            cell.fill.fore_color.rgb = bg
        else:
            cell.fill.background()
        pad_l = box_side(cst, "left")
        pad_r = box_side(cst, "right")
        pad_t = box_side(cst, "top")
        cell.margin_left = emu(pad_l)
        cell.margin_right = emu(pad_r)
        cell.margin_top = emu(pad_t)
        cell.margin_bottom = emu(pad_t)
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE

        tf = cell.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.alignment = ALIGN_MAP.get((fs.get("_align") or "left").lower(), PP_ALIGN.LEFT)
        lh = fs["_line"] or (fs["_size"] * 1.35)
        p.line_spacing = Pt(lh * 0.75)
        runs = self.inline_runs(el, cst)
        if not runs:
            runs = [("t", "", cst)]
        for kind, text, s in runs:
            if kind in ("br",):
                continue
            f2 = s if "_size" in s else finalize_style(s)
            r = p.add_run()
            apply_font(r, f2, text)

        # 边框
        spec = {}
        for side, key in (("L", "border-left"), ("R", "border-right"),
                          ("T", "border-top"), ("B", "border-bottom")):
            v = cst.get(key) or cst.get("border")
            if not v:
                spec[side] = None
                continue
            m = re.match(r"\s*([\d.]+)px\s+(\w+)\s+(.+)$", v)
            if m and float(m.group(1)) > 0:
                col = parse_color(m.group(3)) or RGBColor(0, 0, 0)
                spec[side] = (float(m.group(1)) * 0.75, rgb_tuple(col))
            else:
                spec[side] = None
        set_cell_borders(cell, spec)

    def prep_table(self, gf):
        tbl = gf._element.graphic.graphicData.tbl
        tblPr = tbl.tblPr
        for a in ("firstRow", "bandRow", "firstCol", "lastRow", "lastCol", "bandCol"):
            tblPr.set(a, "0")

    # ---------- 输出 ----------
    def run(self):
        self.load()
        if not self.slides:
            print("HTML2PPTX_FAIL reason=no_slides")
            return 2
        self.apply_page_filter()
        self.build()
        self.save()
        return 0

    def apply_page_filter(self):
        """按 --pages 裁剪待转换页，并用原页码标注，方便对照 HTML。"""
        spec = getattr(self.args, "pages", None)
        total = len(self.slides)
        picked = parse_pages(spec, total)
        if picked is None:
            self.page_numbers = list(range(1, total + 1))
            return
        if not picked:
            self.report.append("pages filter matched nothing")
            self.slides = []
            return
        self.slides = [self.slides[i] for i in picked]
        self.page_numbers = [i + 1 for i in picked]
        self.report.append("pages filter -> %s (of %d)"
                           % (",".join(str(n) for n in self.page_numbers), total))

    def save(self):
        out = self.args.out
        if os.path.exists(out) and self.args.backup:
            bdir = os.path.join(os.path.dirname(os.path.abspath(out)), "pptx_backup")
            os.makedirs(bdir, exist_ok=True)
            import shutil
            import time
            stem = os.path.splitext(os.path.basename(out))[0]
            dst = os.path.join(bdir, "%s_%s.pptx" % (stem, time.strftime("%Y%m%d_%H%M%S")))
            shutil.copy2(out, dst)
            self.report.append("backup %s" % dst)
        self.prs.save(out)
        if self.geom_enabled:
            import json
            gpath = self.args.dump_geometry
            if gpath is True or gpath == "":
                gpath = os.path.splitext(out)[0] + ".geometry.json"
            with open(gpath, "w", encoding="utf-8") as f:
                json.dump({"slide": [self.vw, self.vh], "items": self.geom},
                          f, ensure_ascii=False, indent=1)
            self.report.append("geometry %s (%d items)" % (gpath, len(self.geom)))
        if self.args.report:
            with open(self.args.report, "w", encoding="utf-8") as f:
                f.write("\n".join(self.report))
        pages = getattr(self, "page_numbers", list(range(1, len(self.slides) + 1)))
        note = ""
        if getattr(self.args, "pages", None):
            note = " pages=%s" % ",".join(str(n) for n in pages)
        print("HTML2PPTX_OK slides=%d shapes=%d texts=%d pics=%d tables=%d%s out=%s"
              % (len(self.slides), self.stats["shape"], self.stats["text"],
                 self.stats["pic"], self.stats["table"], note, out))


# ============================================================
# 单元格边框
# ============================================================
def set_cell_borders(cell, spec):
    tcPr = cell._tc.get_or_add_tcPr()
    for tag in ("a:lnL", "a:lnR", "a:lnT", "a:lnB"):
        for e in tcPr.findall(qn(tag)):
            tcPr.remove(e)
    for i, tag in enumerate(("a:lnL", "a:lnR", "a:lnT", "a:lnB")):
        ln = etree.Element(qn(tag))
        val = spec.get(tag[-1])
        if val:
            w, color = val
            ln.set("w", str(int(w * 12700)))
            ln.set("cap", "flat")
            ln.set("cmpd", "sng")
            ln.set("algn", "ctr")
            sf = etree.SubElement(ln, qn("a:solidFill"))
            c = etree.SubElement(sf, qn("a:srgbClr"))
            c.set("val", "%02X%02X%02X" % tuple(int(x) for x in color))
            pd = etree.SubElement(ln, qn("a:prstDash"))
            pd.set("val", "solid")
        else:
            ln.set("w", "0")
            etree.SubElement(ln, qn("a:noFill"))
        tcPr.insert(i, ln)


# ============================================================
# CLI
# ============================================================
def parse_pages(spec, total):
    """解析 "1,6,17" / "3-5" / "1,4-6,20" 为 0 基索引列表。

    返回 None 表示不筛选。越界页码会被裁掉并在 stderr 提示。
    """
    if not spec:
        return None
    picked, dropped = [], []
    for part in str(spec).split(","):
        part = part.strip()
        if not part:
            continue
        m = re.match(r"^(\d+)\s*-\s*(\d+)$", part)
        if m:
            a, b = int(m.group(1)), int(m.group(2))
            if a > b:
                a, b = b, a
            idxs = list(range(a, b + 1))
        elif part.isdigit():
            idxs = [int(part)]
        else:
            dropped.append(part)
            continue
        for n in idxs:
            if 1 <= n <= total:
                if (n - 1) not in picked:
                    picked.append(n - 1)
            else:
                dropped.append(str(n))
    if dropped:
        sys.stderr.write("pages out of range ignored: " + ",".join(dropped) + " (total=" + str(total) + ")" + chr(10))
    picked.sort()
    return picked


def main(argv=None):
    ap = argparse.ArgumentParser(description="HTML 幻灯片转可编辑 PPTX")
    ap.add_argument("html")
    ap.add_argument("-o", "--out", required=True)
    ap.add_argument("--report", default=None)
    ap.add_argument("--viewport", default=None, help="如 960x540")
    ap.add_argument("--select", default=".slide, section.slide, .page, .slider-page")
    ap.add_argument("--skip", action="append", default=None)
    ap.add_argument("--no-omit-background", action="store_true")
    ap.add_argument("--no-backup", dest="backup", action="store_false")
    ap.add_argument("--dump-geometry", nargs="?", const=True, default=None,
                    help="导出每个形状的期望坐标到 .geometry.json，配合 verify_geometry.py 校验")
    ap.add_argument("--auto-wrap", action="store_true",
                    help="交给 PowerPoint 自动折行（便于大幅改字，但可能与原图行数不同）")
    ap.add_argument("--inline-math", action="store_true",
                    help="含上下标的段落改用行内 OMML 公式（实验特性，可能与基字拆散）")
    ap.add_argument("--pages", default=None,
                    help="只转换指定页，如 1,6,17 或 3-5；页码从 1 开始，对应 HTML 里 .slide 的顺序")
    args = ap.parse_args(argv)

    args.skip = (args.skip or []) + DEFAULT_SKIP_SELECTORS
    conv = Converter(args)
    return conv.run()


if __name__ == "__main__":
    sys.exit(main())
