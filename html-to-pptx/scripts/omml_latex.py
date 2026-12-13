# -*- coding: utf-8 -*-
"""omml_latex.py —— 把简化 LaTeX 片段转成 PowerPoint 原生公式（OMML）。

只支持本类演示文稿需要的子集：

    _{...} / ^{...}      下标 / 上标
    \\mathrm{...}        正体（函数名、缩写）
    \\lambda \\mu \\sigma   希腊字母
    \\odot \\| \\quad     常用符号与间距
    { }                  分组（不分层）

设计要点：
  * 输出放在 a14:m > m:oMathPara 里，是**段级**公式，不嵌在文字流中。
    行内公式会把基字与上下标拆开，这一点在 HTML→PPT 转换里反复踩过。
  * 每个 m:r 都要带 a:rPr（sz / 颜色）才会按设定渲染。
"""
from __future__ import annotations

import re

from lxml import etree
from pptx.oxml.ns import qn

M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
A14 = "http://schemas.microsoft.com/office/drawing/2010/main"
XMLSP = "http://www.w3.org/XML/1998/namespace"

etree.register_namespace("a14", A14)
etree.register_namespace("m", M_NS)

GREEK = {
    "alpha": "α", "beta": "β", "gamma": "γ", "delta": "δ",
    "epsilon": "ε", "theta": "θ", "lambda": "λ", "mu": "μ",
    "sigma": "σ", "tau": "τ", "phi": "φ", "omega": "ω",
    "Delta": "Δ", "Sigma": "Σ", "Omega": "Ω",
}

SYMBOLS = {
    "odot": "⊙", "|": "‖", "quad": " ", ",": " ",
    "cdot": "·", "times": "×", "sum": "∑", "in": "∈",
    "le": "≤", "ge": "≥", "infty": "∞", "approx": "≈",
}


def _mq(tag):
    return "{%s}%s" % (M_NS, tag)


class _Run:
    """一个 m:r 节点所需的全部信息。"""

    def __init__(self, text, upright=False, italic=True):
        self.text = text
        self.upright = upright
        self.italic = italic


def tokenize(src):
    """把 LaTeX 片段切成 (type, payload) 序列。

    类型：'run'（普通字符）、'sub'、'sup'、'space'
    """
    out = []
    i = 0
    n = len(src)
    while i < n:
        ch = src[i]
        if ch == "\\":
            m = re.match(r"\\([A-Za-z]+|.)", src[i:])
            if not m:
                i += 1
                continue
            name = m.group(1)
            i += len(m.group(0))
            if name in ("mathrm", "text", "operatorname"):
                body, i = _read_group(src, i)
                out.append(("run", {"text": body, "upright": True}))
            elif name in GREEK:
                out.append(("run", {"text": GREEK[name], "upright": False}))
            elif name in SYMBOLS:
                out.append(("run", {"text": SYMBOLS[name], "upright": True}))
            elif name == " ":
                out.append(("space", " "))
            else:
                out.append(("run", {"text": name, "upright": True}))
            continue
        if ch in "_^":
            kind = "sub" if ch == "_" else "sup"
            i += 1
            # 脚本内容：{...} 或单个字符
            if i < n and src[i] == "{":
                body, i = _read_group(src, i)
            else:
                body, i = (src[i:i + 1], i + 1)
            out.append((kind, body))
            continue
        if ch == " ":
            out.append(("space", " "))
            i += 1
            continue
        # 普通字符，按"到的下一个特殊字符"整体取出，保留斜体
        j = i
        while j < n and src[j] not in "\\_^{} ":
            j += 1
        if j == i:
            j = i + 1
        out.append(("run", {"text": src[i:j], "upright": False}))
        i = j
    return out


def _read_group(src, i):
    """从 i 处（应为 '{'）读出成组内容，返回 (内容, 新位置)。"""
    assert src[i] == "{"
    depth, j = 0, i
    while j < len(src):
        if src[j] == "{":
            depth += 1
        elif src[j] == "}":
            depth -= 1
            if depth == 0:
                return src[i + 1:j], j + 1
        j += 1
    return src[i + 1:], len(src)


def parse_nodes(src):
    """把 token 流合并成节点序列。

    节点：{'base': run, 'sub': str, 'sup': str}
    """
    toks = tokenize(src)
    nodes = []          # [{'base': _Run, 'sub': str|None, 'sup': str|None}]
    for kind, payload in toks:
        if kind == "run":
            nodes.append({"base": _Run(payload["text"], upright=payload["upright"]),
                          "sub": None, "sup": None})
        elif kind == "space":
            nodes.append({"base": _Run(payload, upright=True, italic=False),
                          "sub": None, "sup": None})
        elif kind in ("sub", "sup"):
            if not nodes:
                nodes.append({"base": _Run("", upright=True),
                              "sub": None, "sup": None})
            # 脚本挂到上一个节点的最后一个字符上
            last = nodes[-1]
            txt = last["base"].text
            if len(txt) > 1:
                head, tail = txt[:-1], txt[-1]
                last["base"].text = head
                nodes.append({"base": _Run(tail, upright=last["base"].upright),
                              "sub": None, "sup": None,
                              "_merge_prev": True})
                last = nodes[-1]
            body = payload.strip()
            upright = bool(re.fullmatch(r"[\d\W_]+", body))
            last[kind] = body
            last["_script_upright"] = upright
    return [n for n in nodes if n["base"].text or n["sub"] or n["sup"]]


def _emit_run(parent, text, sz, color, upright=False, italic=False):
    if not text:
        return
    r = etree.SubElement(parent, _mq("r"))
    if upright or italic:
        rPr = etree.SubElement(r, _mq("rPr"))
        etree.SubElement(rPr, _mq("sty")).set(_mq("val"), "p" if upright else "i")
    arPr = etree.SubElement(r, qn("a:rPr"))
    arPr.set("lang", "en-US")
    arPr.set("sz", str(int(sz)))
    if italic:
        arPr.set("i", "1")
    fill = etree.SubElement(arPr, qn("a:solidFill"))
    etree.SubElement(fill, qn("a:srgbClr")).set("val", str(color).upper())
    t = etree.SubElement(r, _mq("t"))
    t.text = text
    t.set("{%s}space" % XMLSP, "preserve")


def build_omml(para_el, latex, sz=1650, color="333333", align="left"):
    """在段落元素 para_el 上挂一个段级 OMML 公式。"""
    m = etree.SubElement(para_el, "{%s}m" % A14)
    om_para = etree.SubElement(m, _mq("oMathPara"))
    pPr = etree.SubElement(om_para, _mq("oMathParaPr"))
    etree.SubElement(pPr, _mq("jc")).set(_mq("val"),
                                         {"left": "left", "center": "center",
                                          "right": "right"}.get(align, "left"))
    om = etree.SubElement(om_para, _mq("oMath"))

    for node in parse_nodes(latex):
        base = node["base"]
        sub, sup = node.get("sub"), node.get("sup")
        if sub and sup:
            s = etree.SubElement(om, _mq("sSubSup"))
            e = etree.SubElement(s, _mq("e"))
            _emit_run(e, base.text, sz, color, upright=base.upright)
            sb = etree.SubElement(s, _mq("sub"))
            _emit_run(sb, sub, sz, color, upright=True)
            sp = etree.SubElement(s, _mq("sup"))
            _emit_run(sp, sup, sz, color, upright=True)
        elif sub:
            s = etree.SubElement(om, _mq("sSub"))
            e = etree.SubElement(s, _mq("e"))
            _emit_run(e, base.text, sz, color, upright=base.upright)
            sb = etree.SubElement(s, _mq("sub"))
            _emit_run(sb, sub, sz, color, upright=True)
        elif sup:
            s = etree.SubElement(om, _mq("sSup"))
            e = etree.SubElement(s, _mq("e"))
            _emit_run(e, base.text, sz, color, upright=base.upright)
            sp = etree.SubElement(s, _mq("sup"))
            _emit_run(sp, sup, sz, color, upright=True)
        else:
            _emit_run(om, base.text, sz, color, upright=base.upright)
    return om
