"""版式工厂 —— 保证任何来源（pptx / 图片 / 只有配色）都能产出一套完整可渲染的 layouts。

坐标系：英寸 (float)，原点左上。画布尺寸来自 spec.canvas。

一个 layout 形如::

    {"role": "content", "boxes": [
        {"kind": "text", "slot": "title", "x":0.7,"y":0.5,"w":11.9,"h":0.9,
         "font": "title", "align": "left", "anchor": "top", "max_lines": 2},
        {"kind": "rect", "x":0.7,"y":1.45,"w":1.0,"h":0.07,"fill":"#3DDC97"},
        {"kind": "line", "x1":0,"y1":7.05,"x2":13.33,"y2":7.05,"color":"#232C42","width":1},
    ]}

kind ∈ text | rect | rounded | ellipse | line
slot ∈ title, subtitle, body, bullets, kpi, kpi_label, image, table, quote,
       source, footer, page_no, logo（外加内部用的 bg / decor）
"""
from __future__ import annotations

from core.util import is_dark, mix, readable_on

ROLES = ("cover", "section", "content", "data", "quote", "end")
# 每个 role 至少要有这些 slot 才算“能渲染”，否则用默认版式补齐
REQUIRED = {
    "cover": ("title",),
    "section": ("title",),
    "content": ("title",),
    "data": ("title",),
    "quote": ("quote", "body", "title"),
    "end": ("title",),
}
CONTENT_SLOTS = ("table", "bullets", "body", "kpi")


# --------------------------------------------------------------------------- #
# box 构造小工具
# --------------------------------------------------------------------------- #

def text_box(slot, x, y, w, h, font="body", align="left", anchor="top",
             max_lines=None, **kw):
    d = {"kind": "text", "slot": slot, "x": round(x, 3), "y": round(y, 3),
         "w": round(w, 3), "h": round(h, 3), "font": font,
         "align": align, "anchor": anchor}
    if max_lines:
        d["max_lines"] = int(max_lines)
    d.update(kw)
    return d


def rect(x, y, w, h, fill=None, line_color=None, line_width=1.0, slot=None, **kw):
    d = {"kind": "rect", "x": round(x, 3), "y": round(y, 3),
         "w": round(w, 3), "h": round(h, 3)}
    if fill:
        d["fill"] = fill
    if line_color:
        d["line_color"] = line_color
        d["line_width"] = line_width
    if slot:
        d["slot"] = slot
    d.update(kw)
    return d


def rounded(x, y, w, h, fill=None, line_color=None, line_width=1.0,
            radius=0.06, slot=None, **kw):
    d = rounded_dict(x, y, w, h, fill, line_color, line_width, radius, slot)
    d.update(kw)
    return d


def rounded_dict(x, y, w, h, fill, line_color, line_width, radius, slot):
    d = {"kind": "rounded", "x": round(x, 3), "y": round(y, 3),
         "w": round(w, 3), "h": round(h, 3), "radius": float(radius)}
    if fill:
        d["fill"] = fill
    if line_color:
        d["line_color"] = line_color
        d["line_width"] = line_width
    if slot:
        d["slot"] = slot
    return d


def ellipse(x, y, w, h, fill=None, line_color=None, line_width=1.0, slot=None, **kw):
    d = {"kind": "ellipse", "x": round(x, 3), "y": round(y, 3),
         "w": round(w, 3), "h": round(h, 3)}
    if fill:
        d["fill"] = fill
    if line_color:
        d["line_color"] = line_color
        d["line_width"] = line_width
    if slot:
        d["slot"] = slot
    d.update(kw)
    return d


def line_box(x1, y1, x2, y2, color, width=1.0, slot=None):
    return {"kind": "line", "x1": round(x1, 3), "y1": round(y1, 3),
            "x2": round(x2, 3), "y2": round(y2, 3),
            "color": color, "width": float(width), **({"slot": slot} if slot else {})}


# --------------------------------------------------------------------------- #
# 网格 / 边距
# --------------------------------------------------------------------------- #

def default_margins(canvas):
    W = float(canvas["width_in"])
    return {"left": round(W * 0.055, 3), "right": round(W * 0.055, 3),
            "top": 0.5, "bottom": 0.5}


def normalize_margins(canvas, margins=None):
    m = default_margins(canvas)
    if margins:
        for k in ("left", "right", "top", "bottom"):
            if margins.get(k) is not None:
                m[k] = float(margins[k])
        for k in ("title_y", "title_h", "body_y"):
            if margins.get(k) is not None:
                m[k] = float(margins[k])
    return m


def _grid(W, H, bg, fg, color, n_v=6, n_h=4):
    """细网格装饰线（低对比，不影响阅读）。"""
    boxes = []
    for i in range(1, n_v):
        x = W * i / n_v
        boxes.append(line_box(x, 0, x, H, color, 0.5))
    for j in range(1, n_h):
        y = H * j / n_h
        boxes.append(line_box(0, y, W, y, color, 0.5))
    return boxes


# --------------------------------------------------------------------------- #
# 主入口
# --------------------------------------------------------------------------- #

def make_default_layouts(palette, fonts, canvas, margins=None, *, decor_style="none",
                         grid_color=None, archetype=None):
    """用配色 + 字体 + 画布 + 边距，生成全套默认版式。"""
    W = float(canvas["width_in"])
    H = float(canvas["height_in"])
    m = normalize_margins(canvas, margins)
    M, R = m["left"], W - m["right"]
    CW = max(2.0, R - M)
    TT = m["top"]
    bg = palette.get("bg", "#FFFFFF")
    fg = palette.get("fg", readable_on(bg))
    muted = palette.get("muted", mix(bg, fg, 0.45))
    accent = palette.get("accent", fg)
    accent2 = palette.get("accent2", accent)
    surface = palette.get("surface", mix(bg, fg, 0.06))
    rule = mix(bg, fg, 0.18)
    dark = is_dark(bg)

    title_y = float(m.get("title_y", TT + 0.05))
    title_h = float(m.get("title_h", 0.95))
    bar_y = title_y + title_h + 0.10
    body_y = float(m.get("body_y", bar_y + 0.30))
    body_h = max(1.2, H - m["bottom"] - 0.30 - body_y)
    footer_y = H - 0.52

    grid = []
    if decor_style == "grid":
        grid = _grid(W, H, bg, fg, grid_color or mix(bg, fg, 0.07))

    # ---------------- cover ----------------
    cover = list(grid)
    cover += [
        ellipse(W - 2.3, -1.5, 3.9, 3.9, fill=mix(bg, accent, 0.14 if dark else 0.10)),
        rect(M, H * 0.31, 1.15, 0.085, fill=accent),
        text_box("title", M, H * 0.355, CW * 0.86, H * 0.26, "title", "left", "top", 2),
        text_box("subtitle", M, H * 0.63, CW * 0.72, H * 0.11, "subtitle", "left", "top", 2),
        text_box("source", M, H * 0.80, CW * 0.6, 0.36, "caption", "left", "top", 1),
        rect(M, H - 0.02, W - 2 * M, 0.02, fill=rule),
        text_box("logo", R - 1.9, H * 0.80, 1.9, 0.34, "caption", "right", "top", 1),
    ]

    # ---------------- section ----------------
    section = list(grid)
    section += [
        rect(W * 0.10, H * 0.375, 0.9, 0.075, fill=accent),
        text_box("title", W * 0.10, H * 0.42, W * 0.80, H * 0.20, "title", "left", "top", 2),
        text_box("subtitle", W * 0.10, H * 0.62, W * 0.66, H * 0.10, "subtitle", "left", "top", 2),
        text_box("page_no", R - 1.2, footer_y, 1.2, 0.34, "caption", "right", "top", 1),
    ]

    # ---------------- content ----------------
    content = list(grid)
    content += [
        text_box("title", M, title_y, CW, title_h, "title", "left", "top", 2),
        text_box("subtitle", M, bar_y - 0.06, CW * 0.8, 0.42, "subtitle", "left", "top", 1),
        rect(M, bar_y, 1.0, 0.065, fill=accent),
        text_box("bullets", M, body_y + 0.08, CW, max(1.0, body_h - 0.08), "body", "left", "top"),
        line_box(M, footer_y - 0.08, R, footer_y - 0.08, rule, 0.75),
        text_box("page_no", R - 1.2, footer_y, 1.2, 0.34, "caption", "right", "top", 1),
        text_box("footer", M, footer_y, CW - 1.4, 0.34, "caption", "left", "top", 1),
    ]

    # ---------------- data（表格页） ----------------
    data = list(grid)
    data += [
        text_box("title", M, title_y, CW, title_h, "title", "left", "top", 2),
        rect(M, bar_y, 1.0, 0.065, fill=accent),
        text_box("table", M, bar_y + 0.30, CW, body_h - 0.30, "body", "left", "top"),
        line_box(M, footer_y - 0.08, R, footer_y - 0.08, rule, 0.75),
        text_box("page_no", R - 1.2, footer_y, 1.2, 0.34, "caption", "right", "top", 1),
    ]

    # ---------------- quote ----------------
    quote = list(grid)
    quote += [
        rect(W * 0.085, H * 0.27, 0.07, H * 0.40, fill=accent),
        text_box("quote", W * 0.14, H * 0.26, W * 0.74, H * 0.44, "title", "left", "mid", 4,
                 italic=True),
        text_box("source", W * 0.14, H * 0.72, W * 0.6, 0.4, "caption", "left", "top", 1),
        text_box("page_no", R - 1.2, footer_y, 1.2, 0.34, "caption", "right", "top", 1),
    ]

    # ---------------- end ----------------
    end = list(grid)
    end += [
        ellipse(-1.9, H - 2.4, 3.9, 3.9, fill=mix(bg, accent2, 0.13 if dark else 0.09)),
        rect(W / 2 - 0.55, H * 0.34, 1.1, 0.08, fill=accent),
        text_box("title", W * 0.15, H * 0.40, W * 0.70, H * 0.20, "title", "center", "top", 1),
        text_box("subtitle", W * 0.15, H * 0.62, W * 0.70, H * 0.10, "subtitle", "center", "top", 2),
        text_box("page_no", R - 1.2, footer_y, 1.2, 0.34, "caption", "right", "top", 1),
    ]

    out = []
    for role, boxes in (("cover", cover), ("section", section), ("content", content),
                        ("data", data), ("quote", quote), ("end", end)):
        out.append({"role": role, "boxes": boxes, "origin": "default"})
    if archetype:
        out[0]["archetype"] = archetype
    return out


# --------------------------------------------------------------------------- #
# 合并 / 校验
# --------------------------------------------------------------------------- #

def slots_of(layout) -> set:
    return {b.get("slot") for b in layout.get("boxes", []) if b.get("slot")}


def has_content_slot(layout) -> bool:
    return bool(slots_of(layout) & set(CONTENT_SLOTS))


def fill_missing_slots(layout, defaults, palette):
    """给一个克隆来的版式补上缺失的必要 slot（只补 title / 页码之类，不动身体）。"""
    role = layout.get("role", "content")
    need = set(REQUIRED.get(role, ("title",)))
    have = slots_of(layout)
    if need <= have:
        return layout, []
    donor = next((d for d in defaults if d["role"] == role), None)
    if donor is None:
        return layout, []
    added = []
    for box in donor["boxes"]:
        slot = box.get("slot")
        if slot and slot in need and slot not in have:
            # 不要重复叠加同一个 slot
            if not _overlaps_any(box, layout["boxes"]):
                layout["boxes"].append(dict(box))
                added.append(slot)
                have.add(slot)
    return layout, added


def _overlaps_any(box, boxes, tol=0.25) -> bool:
    """粗略重叠检测：中心点落在别的 box 里就算重叠。"""
    if box.get("kind") == "line":
        return False
    cx = box.get("x", 0) + box.get("w", 0) / 2
    cy = box.get("y", 0) + box.get("h", 0) / 2
    for o in boxes:
        if o.get("kind") == "line" or o.get("slot") == box.get("slot"):
            continue
        if (o.get("x", 0) - tol <= cx <= o.get("x", 0) + o.get("w", 0) + tol and
                o.get("y", 0) - tol <= cy <= o.get("y", 0) + o.get("h", 0) + tol):
            return True
    return False


def ensure_layouts(layouts, palette, fonts, canvas, margins=None, *, decor_style="none",
                   grid_color=None, archetype=None):
    """补齐缺失 role，返回 (layouts, notes)。"""
    defaults = make_default_layouts(palette, fonts, canvas, margins, decor_style=decor_style,
                                    grid_color=grid_color, archetype=archetype)
    by_role = {}
    notes = []
    for lay in layouts or []:
        role = lay.get("role")
        if role in ROLES:
            by_role.setdefault(role, lay)
    out = []
    for d in defaults:
        role = d["role"]
        got = by_role.get(role)
        if got and got.get("boxes"):
            got, added = fill_missing_slots(got, defaults, palette)
            if role in ("content", "data") and not has_content_slot(got):
                notes.append(f"role={role} 克隆版式无正文槽位，回退默认版式")
                got = d
            out.append(got)
            if added:
                notes.append(f"role={role} 补 slot: {', '.join(added)}")
        else:
            out.append(d)
            notes.append(f"role={role} 缺失，用配色生成默认版式")
    return out, notes


def content_region(layout, canvas, margins=None, need_h=0.0):
    """内容区：取所有正文槽位（table/bullets/body/kpi）的并集包围盒。

    单一「最大 box」在「学到多 item 列表」的版式里会退化成一条，
    故用并集；并集高度不足 need_h 时回退到按边距推算的整页正文区。
    """
    boxes = [b for b in layout.get("boxes", [])
             if b.get("kind") == "text" and b.get("slot") in CONTENT_SLOTS]
    if boxes:
        x0 = min(b["x"] for b in boxes)
        y0 = min(b["y"] for b in boxes)
        x1 = max(b["x"] + b["w"] for b in boxes)
        y1 = max(b["y"] + b["h"] for b in boxes)
        best = {"kind": "text", "slot": "body", "x": round(x0, 3), "y": round(y0, 3),
                "w": round(x1 - x0, 3), "h": round(y1 - y0, 3),
                "font": boxes[0].get("font", "body"), "align": "left", "anchor": "top"}
        if best["h"] >= need_h or need_h <= 0:
            return best
        # 高度不够 → 用整页正文区，但保留学到的左右边距
        W = float(canvas["width_in"])
        H = float(canvas["height_in"])
        m = normalize_margins(canvas, margins)
        bottom = min(y0 + max(need_h, H - y0 - m["bottom"] - 0.45), H - 0.55)
        return {"kind": "text", "slot": "body", "x": best["x"], "y": best["y"],
                "w": round(min(best["w"] + (m["left"] - 0), W - best["x"] - m["right"]), 3)
                if best["w"] < W * 0.5 else best["w"],
                "h": round(max(need_h, bottom - best["y"]), 3),
                "font": best["font"], "align": "left", "anchor": "top"}
    W = float(canvas["width_in"])
    H = float(canvas["height_in"])
    m = normalize_margins(canvas, margins)
    y = 1.95
    return {"kind": "text", "slot": "body", "x": m["left"], "y": y,
            "w": W - m["left"] - m["right"], "h": H - y - m["bottom"] - 0.35,
            "font": "body", "align": "left", "anchor": "top"}
