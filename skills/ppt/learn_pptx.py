"""从 .pptx 里"拍"下风格：配色 / 字体 / 版式 / 装饰。

做法：
1. 逐页逐 shape 扫描（含 group 递归），把 solid fill、字体色、表格填充、线条色
   连同「权重」（填充按面积、文字按 字数×字号）记下来；
2. dedupe → 按角色推断 bg / fg / accent / accent2 / muted / surface；
3. 按字号 + 位置聚类出 title / subtitle / body / caption 四档字体；
4. 给每页 classify（cover/section/content/data/quote/end），同类里挑「最典型」一页，
   把该页真实 shape 的几何（x/y/w/h）、填充、线条、圆角、字号、对齐 **克隆**成 layout.boxes；
5. 装饰 shape（色块 / 线条 / 页码）一并抽出来，供 build 复现。
"""
from __future__ import annotations

import re
import statistics
from collections import Counter, defaultdict
from pathlib import Path

from pptx import Presentation
from pptx.enum.dml import MSO_FILL
from pptx.enum.shapes import MSO_SHAPE, MSO_SHAPE_TYPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN

from core.util import (char_len, color_distance, contrast_ratio, dedupe_colors,
                       has_cjk, hex_to_rgb, is_dark, mix, readable_on, rel_path,
                       shift)
from skills.ppt.layouts import ellipse, line_box, rect, rounded, text_box

EMU = 914400.0
BULLET_CHARS = "•·◦▪▫‣⁃∙-–—*"

DEFAULT_FAMILY_FALLBACK = ["PingFang SC", "Microsoft YaHei", "Helvetica Neue", "Arial"]


# --------------------------------------------------------------------------- #
# 基础读取
# --------------------------------------------------------------------------- #

def _inch(v):
    try:
        return float(v) / EMU if v is not None else 0.0
    except (TypeError, ValueError):
        return 0.0


def _color_of(color_format):
    """color_format → '#RRGGBB'（拿不到就 None）。"""
    try:
        if color_format is None or color_format.type is None:
            return None
        rgb = color_format.rgb
        if rgb is None:
            return None
        return "#" + str(rgb).upper()
    except Exception:  # theme color / 继承色
        return None


def _iter_shapes(shapes):
    for sh in shapes:
        try:
            if sh.shape_type == MSO_SHAPE_TYPE.GROUP:
                yield from _iter_shapes(sh.shapes)
                continue
        except Exception:
            pass
        yield sh


def _saturation(color) -> float:
    r, g, b = hex_to_rgb(color)
    mx, mn = max(r, g, b), min(r, g, b)
    if mx == 0:
        return 0.0
    return (mx - mn) / mx


def _shape_fill(sh):
    try:
        f = sh.fill
        if f.type == MSO_FILL.SOLID:
            return _color_of(f.fore_color)
    except Exception:
        pass
    return None


def _shape_line(sh):
    """→ (color, width_pt)"""
    try:
        ln = sh.line
    except Exception:
        return None, 0.0
    width = 0.0
    try:
        if ln.width is not None:
            width = float(ln.width) / 12700.0
    except Exception:
        width = 0.0
    color = _color_of(getattr(ln, "color", None))
    if color and width == 0.0:
        width = 1.0
    return color, width


def _shape_kind(sh):
    """rect / rounded / ellipse / line / picture"""
    try:
        st = sh.shape_type
    except Exception:
        st = None
    if st == MSO_SHAPE_TYPE.LINE:
        return "line"
    if st == MSO_SHAPE_TYPE.PICTURE:
        return "picture"
    if st == MSO_SHAPE_TYPE.TEXT_BOX:
        return "textbox"
    try:
        ast = sh.auto_shape_type
    except Exception:
        ast = None
    if ast is not None:
        if ast == MSO_SHAPE.OVAL:
            return "ellipse"
        if "ROUND" in str(ast):
            return "rounded"
        return "rect"
    return "rect"


def _guess_size(tf, h_in, n_paras):
    """字号被继承（None）时按框高估算。"""
    if h_in <= 0:
        return 18.0
    est = (h_in * 72.0) / max(1, n_paras) / 1.45
    return max(9.0, min(54.0, round(est)))


def _run_size(run, p, tf, h_in, n_paras):
    try:
        if run.font.size is not None:
            return float(run.font.size.pt)
    except Exception:
        pass
    return None


def _read_text_frame(sh, h_in):
    """→ dict(paras=[{text, runs:[...], align}], anchor, sizes, chars)"""
    tf = sh.text_frame
    paras = []
    h_in = max(h_in, 0.2)
    n_raw = len([p for p in tf.paragraphs])
    sizes = []
    for p in tf.paragraphs:
        runs = []
        text_parts = []
        for run in p.runs:
            text_parts.append(run.text or "")
            size = _run_size(run, p, tf, h_in, n_raw)
            color = _color_of(run.font.color) if run.font is not None else None
            family = None
            try:
                family = run.font.name
            except Exception:
                family = None
            bold = None
            try:
                bold = run.font.bold
            except Exception:
                pass
            italic = None
            try:
                italic = run.font.italic
            except Exception:
                pass
            runs.append({"text": run.text or "", "size": size, "color": color,
                         "family": family, "bold": bold, "italic": italic})
            if size:
                sizes.append(size)
        text = "".join(text_parts)
        if not text.strip() and not runs:
            continue
        align = None
        try:
            if p.alignment is not None:
                align = str(p.alignment).lower()
        except Exception:
            pass
        space_after = None
        try:
            if p.space_after is not None:
                space_after = float(p.space_after.pt)
        except Exception:
            pass
        lvl = 0
        try:
            lvl = int(p.level or 0)
        except Exception:
            pass
        paras.append({"text": text, "runs": runs, "align": align,
                      "space_after": space_after, "level": lvl})
    if not paras:
        return None
    fallback = _guess_size(tf, h_in, max(1, len(paras)))
    for para in paras:
        for r in para["runs"]:
            if not r["size"]:
                r["size"] = fallback
    sizes = [r["size"] for para in paras for r in para["runs"] if r["size"]] or [fallback]
    anchor = "top"
    try:
        va = tf.vertical_anchor
        if va == MSO_ANCHOR.MIDDLE:
            anchor = "mid"
        elif va == MSO_ANCHOR.BOTTOM:
            anchor = "bottom"
    except Exception:
        pass
    return {"paras": paras, "anchor": anchor, "sizes": sizes,
            "chars": sum(char_len(p["text"]) for p in paras),
            "text": "\n".join(p["text"] for p in paras).strip()}


def _read_table(sh):
    rows = []
    fills = Counter()
    try:
        table = sh.table
    except Exception:
        return None
    for r in table.rows:
        row = []
        for c in r.cells:
            row.append((c.text or "").strip())
            col = _color_of(c.fill.fore_color) if c.fill is not None else None
            if col:
                fills[col] += 1
        rows.append(row)
    return {"rows": rows, "fills": dict(fills),
            "n_rows": len(rows), "n_cols": max((len(r) for r in rows), default=0)}


# --------------------------------------------------------------------------- #
# 单页记录
# --------------------------------------------------------------------------- #

def _slide_bg(slide, default):
    try:
        f = slide.background.fill
        if f.type == MSO_FILL.SOLID:
            return _color_of(f.fore_color) or default
    except Exception:
        pass
    try:
        cSld = slide.element.cSld
        bg = cSld.find("{http://schemas.openxmlformats.org/drawingml/2006/main}bg")
        if bg is not None:
            srgb = bg.find(".//{http://schemas.openxmlformats.org/drawingml/2006/main}srgbClr")
            if srgb is not None:
                return "#" + str(srgb.get("val", "")).upper()
    except Exception:
        pass
    return None


def _slide_record(slide, index, W, H, default_bg):
    rec = {"index": index, "bg": _slide_bg(slide, default_bg), "shapes": [],
           "max_size": 0.0, "chars": 0, "has_table": False, "n_nums": 0,
           "n_text": 0, "area": W * H}
    for sh in _iter_shapes(slide.shapes):
        try:
            x, y = _inch(sh.left), _inch(sh.top)
            w, h = _inch(sh.width), _inch(sh.height)
        except Exception:
            continue
        if w <= 0 or h <= 0:
            continue
        kind = _shape_kind(sh)
        rec_shape = {"kind": kind, "name": getattr(sh, "name", ""),
                     "x": x, "y": y, "w": w, "h": h,
                     "fill": _shape_fill(sh), "rot": 0.0}
        try:
            if sh.rotation:
                rec_shape["rot"] = float(sh.rotation)
        except Exception:
            pass
        lc, lw = _shape_line(sh)
        rec_shape["line_color"], rec_shape["line_width"] = lc, lw
        try:
            if kind == "rounded" and sh.adjustments:
                rec_shape["radius"] = float(sh.adjustments[0])
        except Exception:
            pass
        if getattr(sh, "has_text_frame", False) and sh.text_frame.text.strip():
            info = _read_text_frame(sh, h)
            if info:
                rec_shape["text"] = info["text"]
                rec_shape["paras"] = info["paras"]
                rec_shape["sizes"] = info["sizes"]
                rec_shape["anchor"] = info["anchor"]
                rec_shape["chars"] = info["chars"]
                rec["max_size"] = max(rec["max_size"], max(info["sizes"]))
                rec["chars"] += info["chars"]
                rec["n_text"] += 1
                rec["n_nums"] += len(re.findall(r"\d", info["text"]))
        if getattr(sh, "has_table", False):
            t = _read_table(sh)
            if t:
                rec_shape["table"] = t
                rec["has_table"] = True
        rec["shapes"].append(rec_shape)
    return rec


# --------------------------------------------------------------------------- #
# 配色
# --------------------------------------------------------------------------- #

def _collect_colors(slides, W, H):
    """→ (ranked [(hex, weight)], meta{hex: {...}})"""
    weight = Counter()
    meta = defaultdict(lambda: {"fill_area": 0.0, "text_units": 0.0,
                                "count": 0, "title": 0, "body": 0, "line": 0.0, "slide_bg": False})
    slide_area = max(0.01, W * H)
    for rec in slides:
        if rec["bg"]:
            weight[rec["bg"]] += slide_area * 1.0
            meta[rec["bg"]]["fill_area"] += slide_area
            meta[rec["bg"]]["count"] += 1
            meta[rec["bg"]]["slide_bg"] = True
        for sh in rec["shapes"]:
            area = sh["w"] * sh["h"]
            if sh.get("fill"):
                weight[sh["fill"]] += area
                meta[sh["fill"]]["fill_area"] += area
                meta[sh["fill"]]["count"] += 1
            if sh.get("line_color"):
                length = max(sh["w"], sh["h"])
                weight[sh["line_color"]] += length * 0.6
                meta[sh["line_color"]]["line"] += length
            for para in sh.get("paras") or []:
                for run in para["runs"]:
                    if not run["color"] or not (run["text"] or "").strip():
                        continue
                    units = char_len(run["text"])
                    w_ = units * max(6.0, run["size"]) / 16.0
                    weight[run["color"]] += w_
                    meta[run["color"]]["text_units"] += units
                    meta[run["color"]]["count"] += 1
                    if run["size"] >= rec["max_size"] * 0.92:
                        meta[run["color"]]["title"] += 1
                    else:
                        meta[run["color"]]["body"] += 1
            if sh.get("table"):
                t = sh["table"]
                cell_area = area / max(1, t["n_rows"] * max(1, t["n_cols"]))
                for col, cnt in t["fills"].items():
                    weight[col] += cell_area * cnt
                    meta[col]["fill_area"] += cell_area * cnt
                    meta[col]["count"] += cnt
    ranked = dedupe_colors([(c, w_) for c, w_ in weight.items()], threshold=24.0, limit=14)
    return ranked, meta


def _infer_palette(ranked, meta, W, H, preferred_bg=None):
    slide_area = max(0.01, W * H)
    colors = [c for c, _ in ranked]
    weights = dict(ranked)
    if not colors:
        colors = ["#FFFFFF"]
        weights = {"#FFFFFF": 1.0}

    def meta_of(c):
        return meta.get(c) or {"fill_area": 0.0, "text_units": 0.0, "count": 0,
                               "title": 0, "body": 0, "line": 0.0, "slide_bg": False}

    # ---- bg：填充面积最大者（且面积足够大），否则按明暗挑 ----
    fill_ranked = sorted(colors, key=lambda c: -meta_of(c)["fill_area"])
    bg = None
    if preferred_bg and preferred_bg in colors:
        bg = preferred_bg
    if bg is None:
        top = fill_ranked[0] if fill_ranked else colors[0]
        total_area = sum(meta_of(c)["fill_area"] for c in colors) or 1.0
        share = meta_of(top)["fill_area"] / total_area
        if share >= 0.28 and meta_of(top)["fill_area"] >= slide_area * 0.5:
            bg = top
    if bg is None:
        bg = "#0B1020" if sum(1 for c in colors if is_dark(c)) > len(colors) / 2 else "#FFFFFF"

    # ---- fg：标题里出现过、与 bg 对比度最高 ----
    ratio = lambda c: contrast_ratio(bg, c)  # noqa: E731
    title_colors = [c for c in colors if meta_of(c)["title"] > 0 and c != bg]
    fg = None
    if title_colors:
        cand = max(title_colors, key=lambda c: (ratio(c), weights.get(c, 0)))
        if ratio(cand) >= 3.0:
            fg = cand
    if fg is None:
        strong = [c for c in colors if c != bg and ratio(c) >= 3.0]
        if strong:
            fg = max(strong, key=lambda c: (meta_of(c)["text_units"], ratio(c)))
    if fg is None:
        fg = readable_on(bg)

    # 对比度兜底：保证 ≥ 4.5
    if ratio(fg) < 4.5:
        fg = readable_on(bg, "#FFFFFF", "#0E1116")

    # ---- accent：饱和度 × 出现权重最大 ----
    def accent_score(c):
        m = meta_of(c)
        occ = min(1.0, (weights.get(c, 1.0) + 1.0) / 6.0)
        return _saturation(c) * (0.55 + 0.45 * occ)

    def pick_accents(exclude, need):
        cands = [c for c in colors
                 if c not in exclude and ratio(c) >= 2.0
                 and color_distance(c, bg) > 30
                 and color_distance(c, fg) > 40
                 and _saturation(c) >= 0.18]
        cands.sort(key=lambda c: (-accent_score(c), -weights.get(c, 0)))
        picked = []
        for c in cands:
            if all(color_distance(c, p) > 42 for p in picked):
                picked.append(c)
            if len(picked) >= need:
                break
        while len(picked) < need:
            base = picked[-1] if picked else fg
            picked.append(shift(base, 0.25 if not is_dark(bg) else -0.25))
        return picked

    accents = pick_accents({bg, fg}, 2)
    accent, accent2 = accents[0], accents[1]

    # ---- muted：正文色，对比度落在 4.5~7 之间 ----
    body_cands = [c for c in colors
                  if c not in (bg, fg, accent, accent2)
                  and meta_of(c)["text_units"] > 0]
    muted = None
    if body_cands:
        cand = max(body_cands, key=lambda c: meta_of(c)["text_units"])
        if 4.5 <= ratio(cand) <= 11:
            muted = cand
    if muted is None:
        muted = mix(bg, fg, 0.55)
        step = 0.55
        while ratio(muted) < 4.5 and step < 0.95:
            step += 0.05
            muted = mix(bg, fg, step)
        if ratio(muted) < 4.5:
            muted = mix(bg, fg, 0.8)

    # ---- surface：卡片面，介于 bg 与 fg 之间 ----
    mid = [c for c in colors if c not in (bg, fg, accent, accent2)
           and 1.04 <= ratio(c) <= 4.4 and color_distance(c, bg) > 10]
    low_sat = [c for c in mid if _saturation(c) <= 0.45]
    pool = low_sat or mid
    surface = (max(pool, key=lambda c: meta_of(c)["fill_area"]) if pool
               else mix(bg, fg, 0.07 if is_dark(bg) else 0.05))
    if color_distance(surface, bg) < 10:
        surface = mix(bg, fg, 0.09 if is_dark(bg) else 0.06)

    return {"bg": bg, "surface": surface, "fg": fg, "muted": muted,
            "accent": accent, "accent2": accent2}, weights


# --------------------------------------------------------------------------- #
# 字体
# --------------------------------------------------------------------------- #

def _collect_runs(slides, W, H):
    runs = []
    for rec in slides:
        for sh in rec["shapes"]:
            for para in sh.get("paras") or []:
                for r in para["runs"]:
                    if not (r["text"] or "").strip() or not r["size"]:
                        continue
                    runs.append({"size": round(float(r["size"]), 1),
                                 "y": sh["y"], "x": sh["x"],
                                 "w": sh["w"], "h": sh["h"],
                                 "units": char_len(r["text"]),
                                 "color": r["color"], "bold": r["bold"],
                                 "family": r["family"], "italic": r["italic"],
                                 "text": r["text"]})
    return runs


def _pick_family(runs):
    c = Counter(r["family"] for r in runs if r["family"])
    if c:
        return c.most_common(1)[0][0]
    return DEFAULT_FAMILY_FALLBACK[0]


def _infer_fonts(runs, palette, W, H):
    if not runs:
        base = 16.0
        return {
            "title": {"family": DEFAULT_FAMILY_FALLBACK[0], "size": 40, "bold": True, "color": palette["fg"]},
            "subtitle": {"family": DEFAULT_FAMILY_FALLBACK[0], "size": 20, "bold": False, "color": palette["muted"]},
            "body": {"family": DEFAULT_FAMILY_FALLBACK[0], "size": base, "bold": False, "color": palette["fg"]},
            "caption": {"family": DEFAULT_FAMILY_FALLBACK[0], "size": 11, "bold": False, "color": palette["muted"]},
        }
    family = _pick_family(runs)
    by_size = defaultdict(list)
    for r in runs:
        by_size[r["size"]].append(r)

    def color_for(group, fallback):
        c = Counter(r["color"] for r in group if r["color"])
        if c:
            top, _ = c.most_common(1)[0]
            if contrast_ratio(top, palette["bg"]) >= 3.0:
                return top
        return fallback

    def bold_for(group):
        vals = [r["bold"] for r in group if r["bold"] is not None]
        if not vals:
            return None
        return sum(1 for v in vals if v) > len(vals) / 2

    sized = sorted(by_size.items(), key=lambda kv: -kv[1].__len__())
    # title：出现在上半区、字号最大
    top_runs = [r for r in runs if r["y"] < H * 0.62]
    title_size = max((r["size"] for r in top_runs), default=max(by_size))
    title_size = min(title_size, 66.0)
    # subtitle：title 的 0.45~0.80 之间、出现最多
    sub_cands = [(s, g) for s, g in sized if abs(s - title_size) > 0.6 and
                 title_size * 0.40 <= s <= title_size * 0.82]
    subtitle_size = max(sub_cands, key=lambda kv: (len(kv[1]), kv[0]))[0] if sub_cands else round(title_size * 0.5, 1)
    # body：字数贡献最大、且 <= title*0.45
    body_pool = [(s, g) for s, g in sized if s <= max(title_size * 0.45, 12.0)]
    if not body_pool:
        body_pool = [(s, g) for s, g in sized if s < title_size]
    if body_pool:
        body_size = max(body_pool, key=lambda kv: sum(r["units"] for r in kv[1]))[0]
    else:
        body_size = 16.0
    # caption：最小的一档（>=8）
    cap_cands = [(s, g) for s, g in sized if s <= max(body_size * 0.85, 9.0)]
    caption_size = min(cap_cands, key=lambda kv: kv[0])[0] if cap_cands else max(9.0, round(body_size * 0.7, 1))

    fonts = {}
    for name, size, fbcolor in (("title", title_size, palette["fg"]),
                                ("subtitle", subtitle_size, palette["muted"]),
                                ("body", body_size, palette["fg"]),
                                ("caption", caption_size, palette["muted"])):
        group = by_size.get(size, runs)
        d = {"family": family, "size": float(size),
             "bold": bool(bold_for(group)) if bold_for(group) is not None else (name == "title"),
             "color": color_for(group, fbcolor)}
        fams = Counter(r["family"] for r in group if r["family"])
        if fams:
            d["family"] = fams.most_common(1)[0][0]
        fonts[name] = d
    # 字号层级修正：保证 title > subtitle > body > caption
    if fonts["subtitle"]["size"] <= fonts["body"]["size"] * 1.05:
        fonts["subtitle"]["size"] = round(max(fonts["body"]["size"] * 1.25, 18), 1)
    if fonts["caption"]["size"] >= fonts["body"]["size"]:
        fonts["caption"]["size"] = round(max(8.5, fonts["body"]["size"] * 0.72), 1)
    if fonts["title"]["size"] <= fonts["subtitle"]["size"]:
        fonts["title"]["size"] = round(fonts["subtitle"]["size"] * 1.9, 1)
    return fonts


# --------------------------------------------------------------------------- #
# 版式分类
# --------------------------------------------------------------------------- #

_END_HINTS = ("谢谢", "感谢", "q&a", "q & a", "thanks", "thank you", "联系", "contact",
              "the end", "敬请指正")


def _is_kpi_text(text, size):
    t = (text or "").strip()
    if not t or size < 20:
        return False
    if not re.search(r"\d", t):
        return False
    resid = re.sub(r"[0-9\.,%+\-−~约\s\$￥¥€/xX×倍万亿kmKMwW:]", "", t)
    return char_len(resid) <= 6


def _classify(rec, idx, n_slides, fonts, palette):
    text = " ".join(sh.get("text", "") for sh in rec["shapes"]).lower()
    if idx == n_slides - 1 and any(h in text for h in _END_HINTS) and rec["chars"] < 120:
        return "end"
    big = rec["max_size"] >= fonts["title"]["size"] * 0.85
    if idx == 0 and big and rec["chars"] <= 90:
        return "cover"
    if rec["has_table"]:
        return "data"
    kpis = [sh for sh in rec["shapes"] if sh.get("text") and _is_kpi_text(sh["text"], max(sh.get("sizes") or [0]))]
    if len(kpis) >= 2 and rec["n_text"] <= len(kpis) + 3:
        return "data"
    if rec["n_text"] == 1 and rec["chars"] >= 40:
        sh = next(s for s in rec["shapes"] if s.get("text"))
        centered = any((p.get("align") or "").startswith("center") for p in sh.get("paras") or [])
        if centered or sh["w"] > rec["area"] ** 0.5 * 0.4:
            return "quote"
    if rec["chars"] <= 42 and rec["n_text"] <= 4 and big:
        return "section"
    if rec["chars"] <= 42 and rec["n_text"] <= 4 and idx in (0, n_slides - 1):
        return "section"
    return "content"


# --------------------------------------------------------------------------- #
# 克隆 shape → layout.boxes
# --------------------------------------------------------------------------- #

def _slot_for(sh, state, fonts, W, H):
    rec_max = state.get("rec_max") or fonts["title"]["size"]
    """heuristic：给一个 shape 定 slot。state 记录已用过的 slot。"""
    used = state["used"]
    kind = sh["kind"]
    sizes = sh.get("sizes") or [0]
    size = max(sizes)
    text = sh.get("text", "")
    y, h = sh["y"], sh["h"]
    if kind == "picture":
        return "image" if "image" not in used else None
    if sh.get("table"):
        return "table" if "table" not in used else None
    if kind == "line":
        return None
    if not text:
        return None
    if "title" not in used and y < H * 0.55 and size >= max(rec_max * 0.88,
                                                             fonts["body"]["size"] * 1.8):
        return "title"
    if y >= H * 0.86 and size <= fonts["caption"]["size"] * 1.45:
        if re.fullmatch(r"[\d/\s\-–—]+", text.strip()):
            return "page_no" if "page_no" not in used else None
        return "footer" if "footer" not in used else None
    if _is_kpi_text(text, size) and size >= max(rec_max * 0.6, fonts["body"]["size"] * 1.5):
        return "kpi" if "kpi" not in used else None
    lines = [p for p in (sh.get("paras") or []) if p["text"].strip()]
    is_list = len(lines) >= 2 or any((p["text"] or "").strip()[:1] in BULLET_CHARS for p in lines)
    if is_list and size <= fonts["body"]["size"] * 1.6:
        return "bullets" if "bullets" not in used else None
    if ("subtitle" not in used and size >= fonts["body"]["size"] * 1.15
            and y < H * 0.78 and sizes):
        return "subtitle"
    if size <= fonts["caption"]["size"] * 1.25:
        return "source" if "source" not in used else None
    return "body" if "body" not in used else None


def _clone_boxes(rec, fonts, palette, W, H):
    """把一页真实 shape 克隆成 layout.boxes。文本内容一律丢弃（只留几何）。"""
    state = {"used": set(), "rec_max": rec.get("max_size") or fonts["title"]["size"]}
    boxes = [rect(0, 0, W, H, fill=palette["bg"], slot="bg")]
    slide_area = W * H
    for sh in sorted(rec["shapes"], key=lambda s: -s["w"] * s["h"]):
        area = sh["w"] * sh["h"]
        if area >= slide_area * 0.86 and sh.get("fill") in (None, palette["bg"]):
            continue  # 整页底色，已有 bg
        kind = sh["kind"]
        box = None
        if kind == "line":
            if sh.get("line_color") and sh["w"] < 0.2 and sh["h"] < 0.2:
                continue
            box = line_box(sh["x"], sh["y"] + sh["h"] / 2,
                           sh["x"] + sh["w"], sh["y"] + sh["h"] / 2,
                           sh.get("line_color") or mix(palette["bg"], palette["fg"], 0.2),
                           max(0.75, sh.get("line_width") or 1.0))
            boxes.append(box)
            continue
        if kind == "picture":
            continue
        slot = _slot_for(sh, state, fonts, W, H)
        if slot:
            state["used"].add(slot)
        if sh.get("table"):
            if slot == "table":
                boxes.append(text_box("table", sh["x"], sh["y"], sh["w"], sh["h"],
                                      "body", "left", "top"))
            continue
        if sh.get("text"):
            if not slot and not sh.get("fill"):
                continue  # 无 role 无底色的文本框 = 原始文案垃圾，丢掉
            font_role = _font_role_for(sh, fonts)
            align = "left"
            for p in sh.get("paras") or []:
                a = (p.get("align") or "")
                if "center" in a:
                    align = "center"
                    break
                if "right" in a:
                    align = "right"
                    break
            if kind in ("rect", "rounded", "ellipse"):
                box = _shape_box(sh, kind)
                if box is None:
                    continue
                box["slot"] = slot or "decor"
                box["text_slot"] = slot
                box["font"] = font_role
                box["align"] = align
                box["anchor"] = sh.get("anchor", "top")
            else:
                box = text_box(slot or "decor", sh["x"], sh["y"], sh["w"], sh["h"],
                               font_role, align, sh.get("anchor", "top"))
                if slot is None and not sh.get("fill"):
                    continue  # 无 role 的裸文本框 = 原始文案残渣
                if sh.get("fill"):
                    box["fill"] = sh["fill"]
                if sh.get("line_color"):
                    box["line_color"] = sh["line_color"]
                    box["line_width"] = sh.get("line_width") or 1.0
            boxes.append(box)
            continue
        if not box:
            box = _shape_box(sh, kind)
            if box:
                boxes.append(box)
    return boxes


def _shape_box(sh, kind):
    fill = sh.get("fill")
    lc = sh.get("line_color")
    lw = sh.get("line_width") or 1.0
    if kind == "ellipse":
        b = ellipse(sh["x"], sh["y"], sh["w"], sh["h"], fill=fill, line_color=lc, line_width=lw)
    elif kind == "rounded":
        b = rounded(sh["x"], sh["y"], sh["w"], sh["h"], fill=fill, line_color=lc,
                    line_width=lw, radius=sh.get("radius") or 0.08)
    else:
        b = rect(sh["x"], sh["y"], sh["w"], sh["h"], fill=fill, line_color=lc, line_width=lw)
    if not fill and not lc:
        return None
    if sh.get("rot"):
        b["rot"] = sh["rot"]
    return b


def _font_role_for(sh, fonts):
    size = max(sh.get("sizes") or [fonts["body"]["size"]])
    best, best_d = "body", 1e9
    for role in ("title", "subtitle", "body", "caption"):
        d = abs(fonts[role]["size"] - size)
        if d < best_d:
            best, best_d = role, d
    return best


# --------------------------------------------------------------------------- #
# 装饰 / 表格 / bullet 摘要
# --------------------------------------------------------------------------- #

def _decor_summary(slides, palette):
    n_ellipse = n_line = n_band = n_round = 0
    grid_like = 0
    for rec in slides:
        v = h = 0
        for sh in rec["shapes"]:
            if sh["kind"] == "ellipse":
                n_ellipse += 1
            elif sh["kind"] == "line":
                n_line += 1
                if sh["w"] < 0.25 and sh["h"] > 2:
                    v += 1
                if sh["h"] < 0.25 and sh["w"] > 2:
                    h += 1
            elif sh["kind"] == "rounded":
                n_round += 1
            if sh["kind"] == "rect" and sh["h"] < 0.14 and sh["w"] > 0.5:
                n_band += 1
        if v >= 3 and h >= 2:
            grid_like += 1
    style = "none"
    if grid_like >= max(1, len(slides) * 0.4):
        style = "grid"
    elif n_ellipse >= 2:
        style = "geo"
    elif n_band >= 2:
        style = "band"
    elif n_line >= 2:
        style = "line"
    ops = []
    if n_ellipse:
        ops.append(f"ellipse×{n_ellipse}")
    if n_band:
        ops.append(f"colorbar×{n_band}")
    if n_line:
        ops.append(f"rule×{n_line}")
    if n_round:
        ops.append(f"card×{n_round}")
    if grid_like:
        ops.append(f"grid-bg×{grid_like}")
    return {"style": style, "ops": ops,
            "geo": {"n_ellipse": n_ellipse, "n_line": n_line,
                    "n_band": n_band, "n_rounded": n_round}}


def _table_style(slides, palette):
    header_fill, header_fg = palette["accent"], palette["bg"]
    border = mix(palette["bg"], palette["fg"], 0.22)
    row_fill = palette["surface"]
    for rec in slides:
        for sh in rec["shapes"]:
            t = sh.get("table")
            if not t or not t["fills"]:
                continue
            fills = sorted(t["fills"].items(), key=lambda kv: -kv[1])
            header_fill = fills[0][0]
            header_fg = palette["bg"] if contrast_ratio(header_fill, palette["bg"]) >= 4.5 else readable_on(header_fill)
            if sh.get("line_color"):
                border = sh["line_color"]
            break
    return {"header_fill": header_fill, "header_fg": header_fg,
            "border": border, "row_fill": row_fill,
            "font_size": None}


def _bullet_style(slides, palette):
    char = "•"
    indent = 0.28
    space_after = 8.0
    found = Counter()
    for rec in slides:
        for sh in rec["shapes"]:
            for p in sh.get("paras") or []:
                t = (p.get("text") or "").strip()
                if t and t[0] in BULLET_CHARS:
                    found[t[0]] += 1
    if found:
        # 去掉减号误报
        chars = [c for c in found if c not in "-–—*"]
        char = max(chars or found, key=lambda c: found[c]) if found else "•"
        if char in "-–—*":
            char = "•"
    for rec in slides:
        for sh in rec["shapes"]:
            for p in sh.get("paras") or []:
                if p.get("space_after"):
                    space_after = p["space_after"]
                    break
    return {"char": char, "indent_in": indent, "space_after_pt": float(space_after)}


# --------------------------------------------------------------------------- #
# 主入口
# --------------------------------------------------------------------------- #

def learn_pptx(path, options=None):
    options = options or {}
    prs = Presentation(str(path))
    W = _inch(prs.slide_width) or 13.333
    H = _inch(prs.slide_height) or 7.5
    n = len(prs.slides._sldIdLst)
    if n == 0:
        raise ValueError(f"pptx 里没有幻灯片: {path}")

    default_bg = options.get("bg")  # None = 未知
    slides = [_slide_record(s, i, W, H, default_bg) for i, s in enumerate(prs.slides)]

    ranked, meta = _collect_colors(slides, W, H)
    palette, weights = _infer_palette(ranked, meta, W, H, options.get("bg"))
    runs = _collect_runs(slides, W, H)
    fonts = _infer_fonts(runs, palette, W, H)

    # 分类
    roles = [_classify(rec, i, len(slides), fonts, palette) for i, rec in enumerate(slides)]
    for rec, role in zip(slides, roles):
        rec["role"] = role

    # 同类里挑「最典型」一页
    cloned = []
    for role in ("cover", "section", "content", "data", "quote", "end"):
        cands = [r for r in slides if r["role"] == role]
        if not cands:
            continue
        med = statistics.median([len(r["shapes"]) for r in cands])
        pick = min(cands, key=lambda r: (abs(len(r["shapes"]) - med), r["index"]))
        boxes = _clone_boxes(pick, fonts, palette, W, H)
        cloned.append({"role": role, "boxes": boxes,
                       "origin": f"clone:{Path(path).name}#{pick['index']}",
                       "source_slide": pick["index"],
                       "source_max_size": round(pick["max_size"], 1),
                       "source_shapes": len(pick["shapes"])})

    # 学到的边距（用于默认版式与补 slot）
    margins = _infer_margins(slides, W, H, fonts)
    decor = _decor_summary(slides, palette)

    from skills.ppt.layouts import ensure_layouts
    layouts, notes = ensure_layouts(
        cloned, palette, fonts, {"width_in": W, "height_in": H}, margins,
        decor_style=decor["style"],
        grid_color=mix(palette["bg"], palette["fg"], 0.06 if is_dark(palette["bg"]) else 0.05))

    spec = {
        "kind": "ppt-style",
        "name": options.get("name") or "camera",
        "canvas": {"width_in": round(W, 4), "height_in": round(H, 4)},
        "palette": {k: v for k, v in palette.items()},
        "fonts": fonts,
        "layouts": layouts,
        "decor": decor,
        "bullet": _bullet_style(slides, palette),
        "table": _table_style(slides, palette),
        "footer": _footer_style(slides, fonts),
        "margins": margins,
        "source": {"type": "pptx", "file": rel_path(path), "slides": len(slides)},
        "meta": {
            "roles": roles,
            "role_counts": {r: roles.count(r) for r in sorted(set(roles))},
            "palette_rank": [{"hex": c, "weight": round(w, 2)} for c, w in ranked[:8]],
            "learn_notes": notes,
        },
    }
    return spec


def _infer_margins(slides, W, H, fonts):
    xs, title_ys, title_hs, body_ys = [], [], [], []
    for rec in slides:
        for sh in rec["shapes"]:
            if not sh.get("text"):
                continue
            size = max(sh.get("sizes") or [0])
            if sh["y"] > H * 0.94:
                continue
            xs.append(sh["x"])
            if size >= fonts["title"]["size"] * 0.8 and sh["y"] < H * 0.5:
                title_ys.append(sh["y"])
                title_hs.append(sh["h"])
            elif fonts["body"]["size"] * 0.8 <= size <= fonts["title"]["size"] * 0.8:
                body_ys.append(sh["y"])
    m = {"left": round(min(xs), 3) if xs else round(W * 0.055, 3),
         "right": round(W * 0.055, 3),
         "top": 0.5, "bottom": 0.5}
    if title_ys:
        m["title_y"] = round(statistics.median(title_ys), 3)
    if title_hs:
        m["title_h"] = round(max(0.55, statistics.median(title_hs)), 3)
    if body_ys:
        m["body_y"] = round(max(m.get("title_y", 0.5) + 1.0, statistics.median(body_ys)), 3)
    if 0 < m["left"] < W * 0.2:
        m["right"] = m["left"]
    return m


def _footer_style(slides, fonts):
    has_pn = False
    for rec in slides:
        for sh in rec["shapes"]:
            t = (sh.get("text") or "").strip()
            if t and sh["y"] > rec["area"] ** 0.5 * 1.0 and re.fullmatch(r"[\d/\s\-–—]+", t):
                has_pn = True
    return {"text": "© {year} {company}", "show_page_number": True, "learned_page_number": has_pn}
