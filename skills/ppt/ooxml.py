"""python-pptx 缺的一些底层能力：单元格边框、表格去样式、形状去阴影。"""
from __future__ import annotations

from pptx.oxml.ns import qn
from pptx.util import Pt


def _sub(parent, tag, **attrs):
    from lxml import etree

    el = etree.SubElement(parent, qn(tag))
    for k, v in attrs.items():
        el.set(k, str(v))
    return el


def cell_border(cell, color: str, width_pt: float = 0.75, sides="LRTB"):
    """给表格单元格加边框（python-pptx 没有公开 API，直接写 a:tcPr 子元素）。

    a:lnL/lnR/lnT/lnB 必须排在 tcPr 最前面，故用 insert(0..3)。
    """
    tcPr = cell._tc.get_or_add_tcPr()
    tags = {"L": "a:lnL", "R": "a:lnR", "T": "a:lnT", "B": "a:lnB"}
    order = [s for s in "LRTB" if s in sides]
    # 先清掉已有边框
    for tag in tags.values():
        for el in tcPr.findall(qn(tag)):
            tcPr.remove(el)
    for i, s in enumerate(order):
        ln = tcPr.makeelement(qn(tags[s]), {})
        ln.set("w", str(int(width_pt * 12700)))
        ln.set("cap", "flat")
        ln.set("cmpd", "sng")
        ln.set("algn", "ctr")
        sf = ln.makeelement(qn("a:solidFill"), {})
        clr = sf.makeelement(qn("a:srgbClr"), {"val": color.lstrip("#").upper()})
        sf.append(clr)
        ln.append(sf)
        dash = ln.makeelement(qn("a:prstDash"), {"val": "solid"})
        ln.append(dash)
        tcPr.insert(i, ln)


def no_table_style(table_shape):
    """去掉模板默认的表格样式（深蓝条纹），一切颜色由我们自己画。"""
    try:
        tbl = table_shape._element.graphic.graphicData.tbl
        tblPr = tbl.find(qn("a:tblPr"))
        if tblPr is not None:
            for attr in ("firstRow", "bandRow", "firstCol", "lastRow", "lastCol", "bandCol"):
                if attr in tblPr.attrib:
                    tblPr.attrib.pop(attr)
            style = tblPr.find(qn("a:tableStyleId"))
            if style is not None:
                tblPr.remove(style)
    except Exception:
        pass


def no_shadow(shape):
    """去掉自动图形默认阴影。"""
    try:
        shape.shadow.inherit = False
    except Exception:
        pass


def no_line(shape):
    try:
        shape.line.fill.background()
    except Exception:
        pass
