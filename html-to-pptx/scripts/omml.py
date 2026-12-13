# -*- coding: utf-8 -*-
"""OMML 公式构造工具 —— 生成 PowerPoint 原生可编辑公式。

用法::

    from omml import add_math, msub, msup, msubsup, mfrac, mr

    def formula(om, sz, color):
        msub(om, "ℒ", "reco", sz, color)
        mr(om, " = ", sz, color)
        mfrac(om, "1", "3", sz, color)

    add_math(paragraph._p, formula, sz=1650, color="333333")

关键点（踩过的坑）:
  * a14:m 必须直接包裹 m:oMathPara，**不要**再套 mc:AlternateContent，
    套了 PowerPoint 打开会报 HRESULT E_FAIL。
  * 每个 m:r 里要带 a:rPr（sz / solidFill），否则字号颜色不生效。
  * 上下标同时存在时用 sSubSup 一个元素，不要 sSub 里再套 sSup。
"""
from lxml import etree
from pptx.oxml.ns import qn

M = "http://schemas.openxmlformats.org/officeDocument/2006/math"
A14 = "http://schemas.microsoft.com/office/drawing/2010/main"
XML = "http://www.w3.org/XML/1998/namespace"

etree.register_namespace("a14", A14)
etree.register_namespace("m", M)


def mq(tag):
    return "{%s}%s" % (M, tag)


def mr(parent, text, sz=1650, color="333333", plain=False, italic=False):
    """往 parent 里追加一个数学 run。

    plain=True  正体（函数名 MSE、下标标签）
    italic=True 斜体（变量 x、z）
    """
    r = etree.SubElement(parent, mq("r"))
    if plain or italic:
        rPr = etree.SubElement(r, mq("rPr"))
        etree.SubElement(rPr, mq("sty")).set(mq("val"), "p" if plain else "i")
    arPr = etree.SubElement(r, qn("a:rPr"))
    arPr.set("lang", "en-US")
    arPr.set("sz", str(int(sz)))
    arPr.set("dirty", "0")
    if italic:
        arPr.set("i", "1")
    sf = etree.SubElement(arPr, qn("a:solidFill"))
    etree.SubElement(sf, qn("a:srgbClr")).set("val", str(color).lstrip("#").upper())
    t = etree.SubElement(r, mq("t"))
    t.text = text
    t.set("{%s}space" % XML, "preserve")
    return r


def msub(om, base, sub, sz=1650, color="333333"):
    s = etree.SubElement(om, mq("sSub"))
    mr(etree.SubElement(s, mq("e")), base, sz, color)
    mr(etree.SubElement(s, mq("sub")), sub, sz, color, plain=True)
    return s


def msup(om, base, sup, sz=1650, color="333333"):
    s = etree.SubElement(om, mq("sSup"))
    mr(etree.SubElement(s, mq("e")), base, sz, color)
    mr(etree.SubElement(s, mq("sup")), sup, sz, color, plain=True)
    return s


def msubsup(om, base, sub, sup, sz=1650, color="333333"):
    s = etree.SubElement(om, mq("sSubSup"))
    mr(etree.SubElement(s, mq("e")), base, sz, color)
    mr(etree.SubElement(s, mq("sub")), sub, sz, color, plain=True)
    mr(etree.SubElement(s, mq("sup")), sup, sz, color, plain=True)
    return s


def mfrac(om, num, den, sz=1650, color="333333"):
    f = etree.SubElement(om, mq("f"))
    mr(etree.SubElement(f, mq("num")), num, sz, color, plain=True)
    mr(etree.SubElement(f, mq("den")), den, sz, color, plain=True)
    return f


def mrad(om, body, deg="", sz=1650, color="333333"):
    r = etree.SubElement(om, mq("rad"))
    pr = etree.SubElement(r, mq("radPr"))
    if not deg:
        etree.SubElement(pr, mq("degHide")).set(mq("val"), "1")
    d = etree.SubElement(r, mq("deg"))
    mr(d, deg, sz, color, plain=True)
    mr(etree.SubElement(r, mq("e")), body, sz, color)
    return r


def add_math(paragraph, builder, sz=1650, color="333333", jc="centerGroup"):
    """把公式挂到 python-pptx 的 paragraph._p 上。"""
    m = etree.SubElement(paragraph, "{%s}m" % A14)
    para = etree.SubElement(m, mq("oMathPara"))
    pPr = etree.SubElement(para, mq("oMathParaPr"))
    etree.SubElement(pPr, mq("jc")).set(mq("val"), jc)
    om = etree.SubElement(para, mq("oMath"))
    builder(om, int(sz), str(color).lstrip("#").upper())
    return om


def latex_like(paragraph, spec, sz=1650, color="333333", jc="centerGroup"):
    """从简化的元组序列构造公式。

    spec 是 [(kind, arg1, arg2...), ...]，kind 取值::

        ("t", 文本)                 正体文本
        ("i", 文本)                 斜体变量
        ("sub", 基, 下标)            正体基
        ("isub", 基, 下标)           斜体基
        ("sup", 基, 上标)
        ("subsup", 基, 下标, 上标)
        ("frac", 分子, 分母)
        ("rad", 被开方数, 次数)
    """
    def build(om, sz_, color_):
        for item in spec:
            k = item[0]
            if k == "t":
                mr(om, item[1], sz_, color_, plain=True)
            elif k == "i":
                mr(om, item[1], sz_, color_, italic=True)
            elif k == "sub":
                msub(om, item[1], item[2], sz_, color_)
            elif k == "isub":
                s = etree.SubElement(om, mq("sSub"))
                mr(etree.SubElement(s, mq("e")), item[1], sz_, color_, italic=True)
                mr(etree.SubElement(s, mq("sub")), item[2], sz_, color_, plain=True)
            elif k == "sup":
                msup(om, item[1], item[2], sz_, color_)
            elif k == "subsup":
                msubsup(om, item[1], item[2], item[3], sz_, color_)
            elif k == "frac":
                mfrac(om, item[1], item[2], sz_, color_)
            elif k == "rad":
                mrad(om, item[1], item[2] if len(item) > 2 else "", sz_, color_)
            else:
                mr(om, str(item[1]), sz_, color_, plain=True)
    return add_math(paragraph, build, sz=sz, color=color, jc=jc)
