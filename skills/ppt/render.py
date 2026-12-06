"""按 spec 把大纲渲染成 pptx —— 纯 python-pptx，无模板文件。

所有坐标来自 spec.layouts[*].boxes 的英寸值；文字用 core.util.char_len 估算
（CJK=2 单位，拉丁=1），二分降字号到 10pt，仍超则截断加 "…"。
"""
from __future__ import annotations

import math
import re
from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt

from core.util import char_len, hex_to_rgb, has_cjk, mix, is_dark, contrast_ratio, readable_on
from skills.ppt import layouts as L
from skills.ppt.ooxml import cell_border, no_shadow, no_table_style

MIN_FONT_PT = 10.0
LINE_HEIGHT = 1.35
EMU_IN = 914400

# 分页阈值
MAX_BULLETS = 5
MAX_PARAS = 3
MAX_KPIS = 4
MAX_TABLE_ROWS = 7


# --------------------------------------------------------------------------- #
# 文字量估算 / 自适应
# --------------------------------------------------------------------------- #

def _units(text):
    return char_len(str(text or ""))


def _max_units_per_line(width_in, font_pt):
    """一行能放下多少 display unit。经验：1 unit ≈ fontSize*0.5pt ≈ fontSize/144 inch。"""
    usable = max(0.3, width_in - 0.12)  # 减去左右内边距
    unit_w = max(0.0001, font_pt / 144.0)
    return max(1, int(usable / unit_w))


def _wrap_lines(text, width_in, font_pt):
    """按 unit 估算折行数（尊重显式换行）。"""
    total = 0
    for chunk in str(text or "").split("\n"):
        per = _max_units_per_line(width_in, font_pt)
        total += max(1, math.ceil(_units(chunk) / per))
    return max(1, total)


def fit_size(texts, width_in, height_in, start_pt, min_pt=MIN_FONT_PT,
             extra_lines=0, indent_in=0.0, spacing_pt=0.0):
    """二分找能装下的最大字号。返回 (font_pt, lines, overflow_flag)。"""
    texts = [str(t or "") for t in texts]
    if not texts:
        return float(start_pt), 1, False
    lo, hi = float(min_pt), float(start_pt)
    best = float(min_pt)
    w = max(0.3, width_in - indent_in)
    line_h_in = lambda pt: pt * LINE_HEIGHT / 72.0  # noqa: E731
    avail_h = max(0.12, height_in - 0.06)

    def lines_for(pt):
        n = 0
        for t in texts:
            n += _wrap_lines(t, w, pt)
        return n + extra_lines

    def fits(pt):
        n = lines_for(pt)
        h = n * line_h_in(pt) + (len(texts) - 1) * spacing_pt / 72.0
        return h <= avail_h

    if fits(hi):
        return hi, lines_for(hi), False
    for _ in range(14):
        mid = (lo + hi) / 2
        if fits(mid):
            best = mid
            lo = mid
        else:
            hi = mid
        if hi - lo < 0.25:
            break
    return round(best, 1), lines_for(best), not fits(best)


def truncate_to_fit(text, width_in, height_in, font_pt, max_lines=None):
    """按行数截断并加省略号。"""
    max_by_h = max(1, int((height_in - 0.06) / max(0.01, font_pt * LINE_HEIGHT / 72.0)))
    limit = min(max_lines or 999, max_by_h)
    per = _max_units_per_line(width_in, font_pt)
    cap_units = per * limit
    if _units(text) <= cap_units:
        return text
    out, used = "", 0
    budget = max(2, cap_units - 4)  # 给省略号留位置
    for ch in str(text):
        u = 2 if has_cjk(ch) else 1
        if used + u > budget:
            break
        out += ch
        used += u
    return out.rstrip() + "…"


# --------------------------------------------------------------------------- #
# 基础绘制
# --------------------------------------------------------------------------- #

def _rgb(hexc):
    return RGBColor(*hex_to_rgb(hexc))


def _emu(inches):
    return Emu(int(round(float(inches) * EMU_IN)))


_ALIGN = {"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER,
          "right": PP_ALIGN.RIGHT, "justify": PP_ALIGN.JUSTIFY}
_ANCHOR = {"top": MSO_ANCHOR.TOP, "mid": MSO_ANCHOR.MIDDLE,
           "bottom": MSO_ANCHOR.BOTTOM}


def _set_font(run, family, size_pt, bold=False, color="#000000", italic=False):
    f = run.font
    f.name = family
    f.size = Pt(max(1.0, float(size_pt)))
    f.bold = bool(bold)
    f.italic = bool(italic)
    f.color.rgb = _rgb(color)
    # 东亚字体也要设，否则中文回落到默认字体
    rPr = run._r.get_or_add_rPr()
    ea = rPr.find(qn("a:ea"))
    if ea is None:
        ea = rPr.makeelement(qn("a:ea"), {})
        latin = rPr.find(qn("a:latin"))
        if latin is not None:
            latin.addnext(ea)
        else:
            rPr.append(ea)
    ea.set("typeface", family)
    cs = rPr.find(qn("a:cs"))
    if cs is None:
        cs = rPr.makeelement(qn("a:cs"), {})
        rPr.append(cs)
    cs.set("typeface", family)


def _textbox(slide, box, margin_lr=0.05, margin_tb=0.03, wrap=True):
    tb = slide.shapes.add_textbox(_emu(box["x"]), _emu(box["y"]),
                                  _emu(box["w"]), _emu(box["h"]))
    tf = tb.text_frame
    tf.word_wrap = wrap
    tf.auto_size = None
    tf.margin_left = Inches(margin_lr)
    tf.margin_right = Inches(margin_lr)
    tf.margin_top = Inches(margin_tb)
    tf.margin_bottom = Inches(margin_tb)
    tf.vertical_anchor = _ANCHOR.get(box.get("anchor", "top"), MSO_ANCHOR.TOP)
    return tb, tf


def _para_fmt(p, align="left", space_before=0.0, space_after=0.0, line_spacing=1.0):
    p.alignment = _ALIGN.get(align, PP_ALIGN.LEFT)
    if space_before:
        p.space_before = Pt(space_before)
    if space_after:
        p.space_after = Pt(space_after)
    if line_spacing and line_spacing != 1.0:
        p.line_spacing = line_spacing


def add_text(slide, box, text, font_spec, warnings, *, label="text", align=None,
             max_lines=None, min_pt=MIN_FONT_PT, bullet=None, italic=False,
             size_override=None):
    """画一段（可多行的）文字，自动缩字号 + 截断。返回实际字号。"""
    text = str(text or "")
    if not text.strip():
        return font_spec["size"]
    align = align or box.get("align", "left")
    start = float(size_override or font_spec.get("size") or 16)
    max_lines = max_lines or box.get("max_lines")
    indent = bullet["indent_in"] if bullet else 0.0
    spacing = bullet["space_after_pt"] if bullet else 0.0
    lines = text.split("\n")
    size, n_lines, overflow = fit_size(lines, box["w"], box["h"], start, min_pt,
                                       indent_in=indent, spacing_pt=spacing)
    if overflow:
        warnings.append(f"{label}: 字号降到 {min_pt}pt 仍超出 {box['w']:.2f}×{box['h']:.2f}in，已截断")
    tb, tf = _textbox(slide, box)
    tf.word_wrap = True
    chunks = [text]
    if overflow or (max_lines and _wrap_lines(text, box["w"] - indent, size) > max_lines):
        chunks = [truncate_to_fit(text, box["w"] - indent, box["h"], size, max_lines)]
    first = True
    for chunk in chunks:
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        _para_fmt(p, align, 0, spacing if bullet else 0)
        for i, line_text in enumerate(chunk.split("\n")):
            if i:
                p = tf.add_paragraph()
                _para_fmt(p, align, 0, spacing if bullet else 0)
            run = p.add_run()
            run.text = line_text
            _set_font(run, font_spec["family"], size, font_spec.get("bold"), font_spec["color"],
                      italic or font_spec.get("italic", False))
            if bullet and line_text.strip():
                _apply_hanging_indent(p, bullet)
    return size


def _apply_hanging_indent(p, bullet):
    """项目符号 + 悬挂缩进（pptx 无公开 API，写 pPr 的 marL/indent + buChar）。"""
    pPr = p._pPr if p._pPr is not None else p._p.get_or_add_pPr()
    marL = int(float(bullet["indent_in"]) * EMU_IN)
    pPr.set("marL", str(marL))
    pPr.set("indent", str(-marL))
    for tag in ("a:buNone", "a:buChar", "a:buAutoNum", "a:buClr", "a:buSzPct", "a:buFont"):
        for el in pPr.findall(qn(tag)):
            pPr.remove(el)
    buFont = pPr.makeelement(qn("a:buFont"), {"typeface": "Arial"})
    pPr.append(buFont)
    buChar = pPr.makeelement(qn("a:buChar"), {"char": bullet.get("char") or "•"})
    pPr.append(buChar)


def _solid(shape, color):
    shape.fill.solid()
    shape.fill.fore_color.rgb = _rgb(color)


def draw_primitive(slide, box, warnings):
    kind = box.get("kind")
    rot = float(box.get("rot") or 0.0)
    if kind in ("rect", "rounded", "ellipse"):
        shp_type = {"rect": MSO_SHAPE.RECTANGLE,
                    "rounded": MSO_SHAPE.ROUNDED_RECTANGLE,
                    "ellipse": MSO_SHAPE.OVAL}[kind]
        shp = slide.shapes.add_shape(shp_type, _emu(box["x"]), _emu(box["y"]),
                                     _emu(max(0.02, box["w"])), _emu(max(0.02, box["h"])))
        no_shadow(shp)
        if box.get("fill"):
            _solid(shp, box["fill"])
        else:
            shp.fill.background()
        if box.get("line_color"):
            shp.line.color.rgb = _rgb(box["line_color"])
            shp.line.width = Pt(float(box.get("line_width") or 1.0))
        else:
            shp.line.fill.background()
        if kind == "rounded":
            try:
                adj = max(0.0, min(0.5, float(box.get("radius") or 0.08)))
                shp.adjustments[0] = adj
            except Exception:
                pass
        if rot:
            shp.rotation = rot
        return shp
    if kind == "line":
        x1, y1, x2, y2 = box["x1"], box["y1"], box["x2"], box["y2"]
        left, top = min(x1, x2), min(y1, y2)
        w = max(0.001, abs(x2 - x1))
        h = max(0.001, abs(y2 - y1))
        shp = slide.shapes.add_connector(1, _emu(left), _emu(top), _emu(left + w), _emu(top + h))
        shp.line.color.rgb = _rgb(box.get("color") or "#999999")
        shp.line.width = Pt(max(0.25, float(box.get("width") or 1.0)))
        return shp
    return None


# --------------------------------------------------------------------------- #
# block 渲染
# --------------------------------------------------------------------------- #

FONT_ROLE_COLOR = {"title": "fg", "subtitle": "muted", "body": "fg", "caption": "muted"}


def _role_font(spec, role):
    fonts = spec.get("fonts") or {}
    base = fonts.get(role) or fonts.get("body") or {}
    pal = spec.get("palette") or {}
    color = base.get("color") or pal.get(FONT_ROLE_COLOR.get(role, "fg"), pal.get("fg", "#000000"))
    if contrast_ratio(color, pal.get("bg", "#FFFFFF")) < 3.0:
        color = pal.get("fg", readable_on(pal.get("bg", "#FFFFFF")))
    return {"family": base.get("family") or "PingFang SC",
            "size": float(base.get("size") or 16),
            "bold": bool(base.get("bold")),
            "color": color}


def _bullets_block(slide, region, items, spec, warnings, label="bullets"):
    font = _role_font(spec, "body")
    bullet = spec.get("bullet") or {"char": "•", "indent_in": 0.28, "space_after_pt": 8}
    n = max(1, len(items))
    # 逐条图文框：每条均匀分高，视觉更稳
    gap = 0.10
    total_h = region["h"]
    each = max(0.30, (total_h - gap * (n - 1)) / n)
    used = []
    for i, item in enumerate(items):
        b = dict(region)
        b["y"] = round(region["y"] + i * (each + gap), 3)
        b["h"] = round(each, 3)
        size = add_text(slide, b, item, font, warnings, label=f"{label}[{i}]",
                        bullet=bullet, min_pt=MIN_FONT_PT)
        used.append(size)
    return min(used) if used else font["size"]


def _kpi_block(slide, region, kpis, spec, warnings):
    pal = spec.get("palette") or {}
    label_font = _role_font(spec, "caption")
    n = len(kpis)
    cols = 4 if n >= 4 and region["w"] > 8 else (3 if n >= 3 else (2 if n >= 2 else 1))
    cols = max(1, min(cols, n))
    rows = math.ceil(n / cols)
    gap = 0.28
    cell_w = (region["w"] - gap * (cols - 1)) / cols
    cell_h = max(1.45, (region["h"] - gap * (rows - 1)) / rows)
    if cell_h * rows > region["h"] + 0.01:  # 放不下就把格子抬高到最小可用高度
        region = dict(region, h=cell_h * rows + gap * (rows - 1))
    value_font = _role_font(spec, "title")
    value_font = dict(value_font)
    value_font["color"] = pal.get("accent", value_font["color"])
    val_h = cell_h * 0.62
    lab_h = cell_h * 0.30
    sizes = []
    for i, kpi in enumerate(kpis):
        r, c = divmod(i, cols)
        x = region["x"] + c * (cell_w + gap)
        y = region["y"] + r * (cell_h + gap)
        if r > 0:
            slide.shapes.add_connector  # noqa: B018  (占位，保持引用)
        if pal.get("surface"):
            card = L.rect(x, y, cell_w, cell_h, fill=pal["surface"])
            shp = draw_primitive(slide, card, warnings)
            if shp is not None and pal.get("bg") and is_dark(pal["bg"]):
                try:
                    shp.line.color.rgb = _rgb(mix(pal["surface"], pal.get("fg", "#FFFFFF"), 0.14))
                    shp.line.width = Pt(0.75)
                except Exception:
                    pass
            bar = L.rect(x, y, 0.055, cell_h, fill=pal.get("accent", "#3DDC97"))
            draw_primitive(slide, bar, warnings)
        vbox = {"kind": "text", "slot": "kpi", "x": x + 0.16, "y": y + cell_h * 0.13,
                "w": cell_w - 0.3, "h": val_h, "align": "left", "anchor": "mid"}
        one_line_pt = min(value_font["size"], max(14.0, (cell_w - 0.3) * 144.0 /
                                                  max(1.0, _units(kpi.get("value", "")))))
        sizes.append(add_text(slide, vbox, kpi.get("value", ""), value_font, warnings,
                              label="kpi.value", min_pt=14, max_lines=1,
                              size_override=one_line_pt))
        lbox = {"kind": "text", "slot": "kpi_label", "x": x + 0.16, "y": y + cell_h * 0.13 + val_h,
                "w": cell_w - 0.3, "h": lab_h, "align": "left", "anchor": "top"}
        add_text(slide, lbox, kpi.get("label", ""), label_font, warnings,
                 label="kpi.label", max_lines=2)
    return min(sizes) if sizes else 0


def _table_block(slide, region, rows, spec, warnings):
    if not rows:
        return
    pal = spec.get("palette") or {}
    tbl_style = spec.get("table") or {}
    font = _role_font(spec, "body")
    n_rows = len(rows)
    n_cols = max(len(r) for r in rows)
    rows = [list(r) + [""] * (n_cols - len(r)) for r in rows]
    # 行高：均匀分，但限制最小 0.32in
    header_h = min(0.52, max(0.34, region["h"] / max(1, n_rows) * 1.05))
    body_h = max(0.24, (region["h"] - header_h) / max(1, n_rows - 1))
    total_h = header_h + body_h * (n_rows - 1)
    if total_h > region["h"]:
        body_h = max(0.22, (region["h"] - header_h) / max(1, n_rows - 1))
        total_h = header_h + body_h * (n_rows - 1)

    shape = slide.shapes.add_table(n_rows, n_cols, _emu(region["x"]), _emu(region["y"]),
                                   _emu(region["w"]), _emu(total_h))
    table = shape.table
    no_table_style(shape)
    # 列宽按内容比例（下限/上限保护）
    weights = []
    for c in range(n_cols):
        wsum = sum(_units(r[c]) for r in rows) / max(1, n_rows)
        weights.append(max(4.0, wsum))
    wsum = sum(weights)
    for c, w in enumerate(weights):
        table.columns[c].width = _emu(max(0.5, region["w"] * w / wsum))
    table.rows[0].height = _emu(header_h)
    for r in range(1, n_rows):
        table.rows[r].height = _emu(body_h)

    header_fill = tbl_style.get("header_fill") or pal.get("accent", "#3DDC97")
    header_fg = tbl_style.get("header_fg") or readable_on(header_fill)
    border = tbl_style.get("border") or mix(pal.get("bg", "#FFF"), pal.get("fg", "#000"), 0.22)
    row_fill = tbl_style.get("row_fill") or pal.get("surface", "#F4F4F4")
    zebra = mix(row_fill, pal.get("bg", "#FFFFFF"), 0.45)

    # 字号自适应：按最长单元格
    longest = max(_units(c) for r in rows for c in r) or 1
    per_col = region["w"] / n_cols
    est_size = min(font["size"], max(MIN_FONT_PT, per_col / max(1.0, longest / 12) * 5.2))
    cell_size = round(max(MIN_FONT_PT, min(16.0, est_size)), 1)
    truncated = 0
    for r in range(n_rows):
        for c in range(n_cols):
            cell = table.cell(r, c)
            cell.margin_left = Inches(0.10)
            cell.margin_right = Inches(0.08)
            cell.margin_top = Inches(0.04)
            cell.margin_bottom = Inches(0.04)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            is_head = r == 0
            cell.fill.solid()
            cell.fill.fore_color.rgb = _rgb(header_fill if is_head
                                            else (zebra if r % 2 == 0 else row_fill))
            tf = cell.text_frame
            tf.word_wrap = True
            text = str(rows[r][c])
            col_w = table.columns[c].width / EMU_IN
            room = cell_size * LINE_HEIGHT / 72.0
            max_l = max(1, int((header_h if is_head else body_h) / max(0.01, room)))
            avail_units = _max_units_per_line(col_w - 0.18, cell_size) * max_l
            if _units(text) > avail_units:
                text = truncate_to_fit(text, col_w - 0.18,
                                       header_h if is_head else body_h, cell_size, max_l)
                truncated += 1
            p = tf.paragraphs[0]
            _para_fmt(p, "left" if not is_head or c == 0 else "left", 0, 0)
            run = p.add_run()
            run.text = text
            _set_font(run, font["family"], cell_size,
                      bold=is_head or c == 0,
                      color=header_fg if is_head else font["color"])
            cell_border(cell, border, 0.75)
    if truncated:
        warnings.append(f"table: {truncated} 个单元格文字过长已截断")
    return cell_size


# --------------------------------------------------------------------------- #
# 大纲 → 页面计划
# --------------------------------------------------------------------------- #

def _split_blocks(blocks):
    """把一页的 blocks 按容量切分，返回 [blocks_page] 列表。"""
    if not blocks:
        return [[]]
    pages = []
    cur = []
    used = {"bullets": 0, "para": 0, "kpi": 0, "table": 0}

    def flush():
        nonlocal cur, used
        if cur:
            pages.append(cur)
        cur = []
        used = {"bullets": 0, "para": 0, "kpi": 0, "table": 0}

    for b in blocks:
        t = b.get("type")
        if t == "bullets":
            items = list(b.get("items") or [])
            while items:
                room = MAX_BULLETS - used["bullets"]
                if room <= 0:
                    flush()
                    room = MAX_BULLETS
                take = items[:room]
                items = items[room:]
                if cur and cur[-1].get("type") == "bullets":
                    cur[-1]["items"].extend(take)
                else:
                    cur.append({"type": "bullets", "items": take})
                used["bullets"] += len(take)
        elif t == "para":
            if used["para"] >= MAX_PARAS:
                flush()
            cur.append(b)
            used["para"] += 1
        elif t == "kpi":
            if used["kpi"] >= MAX_KPIS:
                flush()
            cur.append(b)
            used["kpi"] += 1
        elif t == "table":
            rows = list(b.get("rows") or [])
            header = rows[:1]
            body = rows[1:]
            step = MAX_TABLE_ROWS - 1
            while body:
                chunk = header + body[:step]
                body = body[step:]
                if cur:
                    flush()
                cur.append({"type": "table", "rows": chunk})
                used["table"] += 1
                if body:
                    flush()
        else:
            if cur and (used["bullets"] or used["para"] or used["kpi"]):
                flush()
            cur.append(b)
    flush()
    return pages or [[]]


def _has_end_section(sections):
    if not sections:
        return False
    last = sections[-1]
    head = (last.get("heading") or "").strip()
    text = head + " " + " ".join(str(b.get("text", "")) for b in last.get("blocks") or [])
    return any(h in text.lower() for h in ("谢谢", "感谢", "thanks", "thank", "q&a", "the end", "联系"))


def plan_pages(spec, deck):
    """→ [(role, payload)]，payload = {'section':..., 'blocks':[...], 'part':i, 'parts':n}"""
    plan = []
    date_str = None
    plan.append(("cover", {"deck": deck, "date": date_str}))
    sections = deck.get("sections") or []
    if not sections:
        plan.append(("content", {"section": {"heading": deck.get("title") or "正文",
                                             "blocks": []}, "blocks": [],
                                 "part": 0, "parts": 1}))
    for sec in sections:
        blocks = sec.get("blocks") or []
        pages = _split_blocks(blocks)
        # 纯 quote 页 → quote 版式；纯 table → data
        for i, chunk in enumerate(pages):
            roles = {b.get("type") for b in chunk}
            if len(chunk) == 1 and "quote" in roles and i == 0:
                role = "quote"
            elif roles and roles <= {"table"}:
                role = "data"
            elif not chunk and i == 0 and not (sec.get("heading") or "").strip():
                continue
            else:
                role = "content"
            heading = sec.get("heading") or ""
            if i > 0:
                heading = f"{heading}（续）" if heading else "（续）"
            plan.append((role, {"section": sec, "blocks": chunk,
                                "part": i, "parts": len(pages), "title": heading}))
    # 结尾页：最后一个 section 若是「谢谢 / Q&A」就用 end 版式
    if _has_end_section(sections):
        for i, item in enumerate(plan):
            if item[0] in ("content", "data") and item[1]["section"] is sections[-1]:
                plan[i] = ("end", {"deck": deck, "section": sections[-1],
                                   "title": sections[-1].get("heading") or "谢谢"})
    else:
        plan.append(("end", {"deck": deck}))
    # 只有标题没有正文的 section → 分隔页
    for i, (role, payload) in enumerate(plan):
        sec = payload.get("section") or {}
        if (role == "content" and not payload.get("blocks")
                and (sec.get("heading") or "").strip()
                and not sec.get("subtitle")):
            plan[i] = ("section", payload)
    return plan


# --------------------------------------------------------------------------- #
# 主渲染
# --------------------------------------------------------------------------- #

class Renderer:
    def __init__(self, spec, options=None):
        self.spec = spec
        self.options = options or {}
        self.warnings = []
        self.used_layouts = []
        canvas = spec.get("canvas") or {"width_in": 13.333, "height_in": 7.5}
        self.W = float(canvas.get("width_in", 13.333))
        self.H = float(canvas.get("height_in", 7.5))
        self.prs = Presentation()
        self.prs.slide_width = _emu(self.W)
        self.prs.slide_height = _emu(self.H)
        self.blank = self.prs.slide_layouts[6]
        self.palette = spec.get("palette") or {}
        self.bg = self.palette.get("bg") or "#FFFFFF"
        self.layouts = {l["role"]: l for l in spec.get("layouts") or []}
        self._normalize_layouts()

    def _normalize_layouts(self):
        """排版守卫：同一版式内纵向叠放的文本槽若互相压边，就地让开。

        学来的版式（尤其从截图推算的标题带）常见 title 高度偏大，压住 subtitle。
        规则：优先压缩上方框（不低于 0.5in），否则把下方框整体下移到留出 gap；
        下方仍有空间才动，动不了就记 warning 交给 add_text 自适应。
        """
        gap = 0.06
        for lay in self.layouts.values():
            texts = [b for b in lay.get("boxes") or []
                     if b.get("kind") == "text" and b.get("slot") not in ("decor", "bg")]
            for upper in texts:
                for lower in texts:
                    if upper is lower:
                        continue
                    uy, uh = float(upper.get("y", 0)), float(upper.get("h", 0))
                    ly, lh = float(lower.get("y", 0)), float(lower.get("h", 0))
                    if ly <= uy:  # 只看上下关系
                        continue
                    ux, uw = float(upper.get("x", 0)), float(upper.get("w", 0))
                    lx, lw = float(lower.get("x", 0)), float(lower.get("w", 0))
                    if ux >= lx + lw - 0.05 or lx >= ux + uw - 0.05:  # 左右不相交
                        continue
                    overlap = (uy + uh) - ly
                    if overlap <= 0.02:
                        continue
                    new_h = round(ly - gap - uy, 3)
                    if new_h >= 0.5:
                        upper["h"] = new_h
                    elif ly + lh + overlap <= self.H - 0.35:
                        lower["y"] = round(ly + overlap, 3)
                    else:
                        upper["h"] = max(0.42, new_h)
                        self.warnings.append(
                            f"版式 {lay.get('role')} 的 {upper.get('slot')} 与 "
                            f"{lower.get('slot')} 空间紧张，已压缩")

    # -- 基础设施 --
    def layout_for(self, role):
        lay = self.layouts.get(role) or self.layouts.get("content")
        if lay is None:
            self.warnings.append(f"缺少 role={role} 版式，用默认生成")
            from skills.ppt.layouts import make_default_layouts
            defaults = make_default_layouts(self.palette, self.spec.get("fonts") or {},
                                            {"width_in": self.W, "height_in": self.H},
                                            self.spec.get("margins"))
            lay = next((d for d in defaults if d["role"] == role), defaults[0])
        self.used_layouts.append(role)
        return lay

    def corner_dot(self, slide, layout):
        """右上角 accent2 小色块 —— 统一的品牌记号。"""
        accent2 = self.palette.get("accent2")
        if not accent2:
            return
        for box in layout.get("boxes", []):
            if box.get("slot") == "logo":
                return  # 该版式已有角标位
        draw_primitive(slide, {"kind": "rect", "x": round(self.W - 0.52, 3), "y": 0.36,
                               "w": 0.15, "h": 0.15, "fill": accent2, "slot": "decor"},
                       self.warnings)
        draw_primitive(slide, {"kind": "rect", "x": round(self.W - 0.86, 3), "y": 0.36,
                               "w": 0.15, "h": 0.15, "fill": accent2, "slot": "decor",
                               "line_color": None}, self.warnings)

    def new_slide(self, layout):
        slide = self.prs.slides.add_slide(self.blank)
        # 纯色背景（铺一个整页矩形，最稳）
        bgbox = None
        for box in layout.get("boxes", []):
            if box.get("slot") == "bg" and box.get("fill"):
                bgbox = box
                break
        full = bgbox or {"kind": "rect", "x": 0, "y": 0, "w": self.W, "h": self.H,
                         "fill": self.bg}
        draw_primitive(slide, {**full, "x": 0, "y": 0, "w": self.W, "h": self.H}, self.warnings)
        return slide

    def region(self, layout, role, need_h=0.0):
        return L.content_region(layout, {"width_in": self.W, "height_in": self.H},
                                self.spec.get("margins"), need_h=need_h)

    def text_boxes(self, layout, slot):
        return [b for b in layout.get("boxes", [])
                if b.get("kind") == "text" and (b.get("slot") == slot or
                                                b.get("text_slot") == slot)]

    def draw_text_slot(self, slide, layout, slot, text, label, **kw):
        boxes = self.text_boxes(layout, slot)
        if not text:
            return
        if not boxes:
            self.warnings.append(f"版式无 slot={slot}，跳过「{text[:12]}…」")
            return
        box = boxes[0]
        role = box.get("font") or ("title" if slot == "title" else "body")
        font = _role_font(self.spec, role)
        add_text(slide, box, text, font, self.warnings, label=label,
                 max_lines=box.get("max_lines"), **kw)

    def draw_decor(self, slide, layout, skip_slots=()):
        """画除 bg 之外的几何装饰 + 文本槽的空底框。"""
        for box in layout.get("boxes", []):
            if box.get("slot") in ("bg",) or box.get("slot") in skip_slots:
                continue
            if box.get("kind") in ("rect", "rounded", "ellipse", "line"):
                # 有 slot 的图形若同时要写文字，留给文字渲染处理
                if box.get("slot") and box.get("slot") not in ("decor",) and box.get("text_slot"):
                    draw_primitive(slide, box, self.warnings)
                    continue
                if box.get("slot") and box.get("slot") != "decor" and box.get("kind") != "line":
                    # 带 slot 的空底框（如卡片）：也画，文字另行覆盖
                    draw_primitive(slide, box, self.warnings)
                    continue
                draw_primitive(slide, box, self.warnings)

    def page_number(self, slide, layout, n):
        footer = self.spec.get("footer") or {}
        if not footer.get("show_page_number", True):
            return
        boxes = self.text_boxes(layout, "page_no")
        box = boxes[0] if boxes else {"kind": "text", "slot": "page_no",
                                      "x": self.W - 1.25, "y": self.H - 0.55,
                                      "w": 1.15, "h": 0.34, "align": "right", "anchor": "top",
                                      "font": "caption"}
        font = _role_font(self.spec, "caption")
        add_text(slide, box, str(n), font, self.warnings, label="page_no", max_lines=1)

    def note(self, slide, text):
        if not text:
            return
        slide.notes_slide.notes_text_frame.text = str(text)

    # -- 各 role 渲染 --
    def render_cover(self, payload, n):
        layout = self.layout_for("cover")
        slide = self.new_slide(layout)
        self.draw_decor(slide, layout, skip_slots=("title", "subtitle", "source", "logo"))
        deck = payload["deck"]
        opts = self.options
        title = opts.get("title") or deck.get("title") or "Untitled"
        self.draw_text_slot(slide, layout, "title", title, "cover.title",
                            size_override=self.spec["fonts"]["title"]["size"])
        self.corner_dot(slide, layout)
        subtitle = deck.get("subtitle") or (deck.get("sections") or [{}])[0].get("heading", "")
        self.draw_text_slot(slide, layout, "subtitle", subtitle, "cover.subtitle")
        import datetime as _dt
        parts = [opts.get("company") or "", opts.get("date") or _dt.date.today().strftime("%Y.%m")]
        footer_text = (self.spec.get("footer") or {}).get("text") or ""
        if "{company}" in footer_text and opts.get("company"):
            line = footer_text.replace("{year}", str(_dt.date.today().year)).replace(
                "{company}", opts["company"])
        else:
            line = " · ".join(p for p in parts if p)
        self.draw_text_slot(slide, layout, "source", line, "cover.source")
        self.note(slide, deck.get("meta", {}).get("note", ""))
        return slide

    def render_section(self, payload, n):
        layout = self.layout_for("section")
        slide = self.new_slide(layout)
        self.draw_decor(slide, layout, skip_slots=("title", "subtitle", "page_no"))
        sec = payload["section"]
        self.draw_text_slot(slide, layout, "title", payload.get("title") or sec.get("heading"),
                            "section.title")
        self.draw_text_slot(slide, layout, "subtitle", sec.get("subtitle"), "section.subtitle")
        self.corner_dot(slide, layout)
        self.page_number(slide, layout, n)
        self.note(slide, sec.get("note"))
        return slide

    def render_body(self, payload, n, role=None):
        role = role or "content"
        layout = self.layout_for(role)
        slide = self.new_slide(layout)
        skip = ("title", "subtitle", "footer", "page_no", "table", "bullets", "body", "kpi", "quote")
        # 先画装饰（卡片底、色块、线条），再画文字
        for box in layout.get("boxes", []):
            slot = box.get("slot")
            if slot in skip or slot == "bg":
                continue
            if box.get("kind") in ("rect", "rounded", "ellipse", "line"):
                draw_primitive(slide, box, self.warnings)
        for box in layout.get("boxes", []):
            if box.get("slot") in ("table", "bullets", "body") and box.get("kind") in (
                    "rect", "rounded", "ellipse"):
                draw_primitive(slide, box, self.warnings)
        self.draw_text_slot(slide, layout, "title", payload.get("title") or
                            payload["section"].get("heading"), "page.title")
        self.draw_text_slot(slide, layout, "subtitle", payload["section"].get("subtitle"),
                            "page.subtitle")
        self.corner_dot(slide, layout)

        needs_kpi = any(b.get("type") == "kpi" for b in payload.get("blocks") or [])
        blocks = payload.get("blocks") or []
        # 纯段落页要预留正文高度：从模板学来的 body 槽可能只有 0.4in 高，
        # 直接套用会把长段落压扁截断。按段落字数估个 need_h，让 content_region
        # 回退到整页正文区。
        need_h = 2.6 if needs_kpi else 0.0
        if not need_h and blocks and all(b.get("type") == "para" for b in blocks):
            chars = sum(char_len(b.get("text") or "") for b in blocks)
            need_h = min(self.H - 2.2, max(1.8, chars * 0.011 + 0.25 * len(blocks)))
        region = self.region(layout, role, need_h=need_h)
        # 单块时占满；多块时按次序切分
        if not blocks:
            self.warnings.append(f"section「{payload['section'].get('heading','')}」无内容块")
        else:
            self.render_blocks(slide, region, blocks, layout)
        self.page_number(slide, layout, n)
        self.note(slide, payload["section"].get("note"))
        return slide

    def render_blocks(self, slide, region, blocks, layout):
        bullets = []
        for b in blocks:
            if b.get("type") == "bullets":
                bullets.extend(b.get("items") or [])
        if bullets:
            self._fill_slot_rect(slide, layout, "bullets")
            _bullets_block(slide, region, bullets, self.spec, self.warnings)
            return
        kpis = [b for b in blocks if b.get("type") == "kpi"]
        tables = [b for b in blocks if b.get("type") == "table"]
        quotes = [b for b in blocks if b.get("type") == "quote"]
        paras = [b for b in blocks if b.get("type") == "para"]
        if kpis:
            _kpi_block(slide, region, kpis, self.spec, self.warnings)
            return
        if tables:
            _table_block(slide, region, tables[0].get("rows") or [], self.spec, self.warnings)
            rest = [b for b in blocks if b not in tables and b.get("type") == "para"]
            if rest:
                pass
            return
        if quotes and not paras:
            font = _role_font(self.spec, "title")
            font = dict(font, size=font["size"] * 0.72, color=self.palette.get("fg", font["color"]))
            add_text(slide, region, quotes[0].get("text", ""), font, self.warnings,
                     label="quote", align="left", italic=True, max_lines=6)
            return
        if paras:
            font = _role_font(self.spec, "body")
            texts = [p.get("text", "") for p in paras]
            n = len(texts)
            gap = 0.14
            # 按字数比例分配高度（而非均分）：短引子不该和白占两倍的行数
            weights = [max(1.0, char_len(t)) for t in texts]
            total_w = sum(weights)
            avail = max(region["h"] - gap * (n - 1), 0.4)
            y = region["y"]
            for i, t in enumerate(texts):
                h = round(max(0.4, avail * weights[i] / total_w), 3)
                if i == n - 1:
                    h = round(max(0.4, region["y"] + region["h"] - y), 3)
                box = dict(region, y=round(y, 3), h=h)
                add_text(slide, box, t, font, self.warnings, label=f"para[{i}]")
                y += h + gap

    def _fill_slot_rect(self, slide, layout, slot):
        for box in layout.get("boxes", []):
            if box.get("slot") == slot and box.get("kind") in ("rect", "rounded", "ellipse"):
                if not box.get("text_slot"):
                    draw_primitive(slide, box, self.warnings)

    def render_quote(self, payload, n):
        layout = self.layout_for("quote")
        slide = self.new_slide(layout)
        for box in layout.get("boxes", []):
            if box.get("kind") in ("rect", "rounded", "ellipse", "line") and box.get("slot") != "bg":
                draw_primitive(slide, box, self.warnings)
        text = " ".join(b.get("text", "") for b in payload.get("blocks") or []
                        if b.get("type") == "quote")
        boxes = self.text_boxes(layout, "quote") or self.text_boxes(layout, "body")
        if boxes:
            font = _role_font(self.spec, boxes[0].get("font") or "title")
            font = dict(font)
            font["size"] = min(font["size"], self.spec["fonts"]["title"]["size"] * 0.8)
            add_text(slide, boxes[0], text or payload["section"].get("heading"), font,
                     self.warnings, label="quote", italic=True,
                     max_lines=boxes[0].get("max_lines"))
        self.draw_text_slot(slide, layout, "source",
                            payload["section"].get("subtitle"), "quote.source")
        self.corner_dot(slide, layout)
        self.page_number(slide, layout, n)
        self.note(slide, payload["section"].get("note"))
        return slide

    def render_end(self, payload, n):
        layout = self.layout_for("end")
        slide = self.new_slide(layout)
        self.draw_decor(slide, layout, skip_slots=("title", "subtitle", "page_no"))
        title = (self.options.get("end_title") or payload.get("title")
                 or "谢谢")
        self.draw_text_slot(slide, layout, "title", title, "end.title")
        sub = self.options.get("company") or payload.get("deck", {}).get("subtitle") or "Q & A"
        self.draw_text_slot(slide, layout, "subtitle", sub, "end.subtitle")
        self.corner_dot(slide, layout)
        self.page_number(slide, layout, n)
        return slide

    # -- 跑 --
    def render(self, deck):
        plan = plan_pages(self.spec, deck)
        n = 0
        for role, payload in plan:
            n += 1
            if role == "cover":
                self.render_cover(payload, n)
            elif role == "section":
                self.render_section(payload, n)
            elif role == "quote":
                self.render_quote(payload, n)
            elif role == "end":
                self.render_end(payload, n)
            else:
                self.render_body(payload, n, role)
        return n


def render(spec, deck, out_path, options=None):
    r = Renderer(spec, options)
    n = r.render(deck)
    out = Path(out_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    r.prs.save(str(out))
    used = []
    for role in r.used_layouts:
        if role not in used:
            used.append(role)
    return {"slides": n, "layouts_used": used, "warnings": r.warnings,
            "out": str(out)}
