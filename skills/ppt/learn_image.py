"""从 png/jpg 截图里"拍"风格：主色 k-means + 明暗判断 + 标题带检测 + 版式原型。

只依赖 PIL + numpy（契约允许）。所有坐标最终换算成英寸。
"""
from __future__ import annotations

import numpy as np
from PIL import Image

from core.util import (contrast_ratio, dedupe_colors, hex_to_rgb, is_dark, mix,
                       readable_on, rel_path, rgb_to_hex, shift)

# 4 个版式原型的 inches 坐标（16:9 基准，画布尺寸不同时整体等比缩放）
ARCHETYPES = {
    "centered-hero": {
        "desc": "居中大标题，上下留白，衬托式构图",
        "title": {"x": 1.55, "y": 2.55, "w": 10.25, "h": 1.75},
        "subtitle": {"x": 2.85, "y": 4.45, "w": 7.6, "h": 0.85},
        "align": "center",
        "sidebar": False,
    },
    "left-editorial": {
        "desc": "左侧大留白 + 左侧对齐标题，杂志感",
        "title": {"x": 0.85, "y": 2.15, "w": 7.6, "h": 1.65},
        "subtitle": {"x": 0.85, "y": 3.95, "w": 6.4, "h": 0.8},
        "align": "left",
        "sidebar": False,
    },
    "split": {
        "desc": "左文右图 / 左侧标题 + 右侧色块",
        "title": {"x": 0.8, "y": 2.2, "w": 6.6, "h": 1.7},
        "subtitle": {"x": 0.8, "y": 4.0, "w": 5.8, "h": 0.8},
        "align": "left",
        "sidebar": True,
    },
    "banded": {
        "desc": "顶部/中部色带强调，标题压在带上",
        "title": {"x": 0.95, "y": 1.25, "w": 9.2, "h": 1.5},
        "subtitle": {"x": 0.95, "y": 2.85, "w": 7.4, "h": 0.8},
        "align": "left",
        "sidebar": False,
    },
}


# --------------------------------------------------------------------------- #
# 图像工具
# --------------------------------------------------------------------------- #

def _load(path, max_w=1200):
    img = Image.open(str(path))
    if img.mode in ("RGBA", "LA", "P"):
        img = img.convert("RGBA")
        bg = Image.new("RGBA", img.size, (255, 255, 255, 255))
        img = Image.alpha_composite(bg, img)
    img = img.convert("RGB")
    scale = min(1.0, max_w / max(1, img.width))
    if scale < 1.0:
        img = img.resize((max(1, int(img.width * scale)), max(1, int(img.height * scale))),
                         Image.LANCZOS)
    return img


def _saturation(color) -> float:
    r, g, b = hex_to_rgb(color)
    mx, mn = max(r, g, b), min(r, g, b)
    return 0.0 if mx == 0 else (mx - mn) / mx


def kmeans_palette(img: Image.Image, k=6, iters=10, sample=20000):
    """手写 k-means（numpy 向量化）。返回 [{'hex','rgb','share','sat'}]，按占比降序。"""
    arr = np.asarray(img, dtype=np.float64).reshape(-1, 3)
    n = arr.shape[0]
    if n > sample:
        idx = np.linspace(0, n - 1, sample).astype(np.int64)
        sub = arr[idx]
    else:
        sub = arr

    # k-means++ 式初始化：第一个取均值最远点
    rs = np.random.RandomState(42)
    centers = [sub[rs.randint(0, sub.shape[0])]]
    for _ in range(1, k):
        d = np.min(((sub[:, None, :] - np.array(centers)[None, :, :]) ** 2).sum(-1), axis=1)
        if d.sum() <= 0:
            centers.append(sub[rs.randint(0, sub.shape[0])])
            continue
        probs = d / d.sum()
        centers.append(sub[rs.choice(sub.shape[0], p=probs)])
    centers = np.array(centers, dtype=np.float64)

    labels = np.zeros(sub.shape[0], dtype=np.int64)
    for _ in range(iters):
        d = ((sub[:, None, :] - centers[None, :, :]) ** 2).sum(-1)
        labels = d.argmin(axis=1)
        moved = False
        for j in range(k):
            mask = labels == j
            if mask.sum() == 0:
                continue
            new = sub[mask].mean(axis=0)
            if np.abs(new - centers[j]).sum() > 0.5:
                moved = True
            centers[j] = new
        if not moved:
            break

    counts = np.bincount(labels, minlength=k).astype(np.float64)
    total = counts.sum() or 1.0
    out = []
    for j in range(k):
        rgb = tuple(int(round(v)) for v in centers[j])
        hexc = rgb_to_hex(rgb)
        out.append({"hex": hexc, "rgb": rgb, "share": float(counts[j] / total),
                    "sat": round(_saturation(hexc), 3)})
    out.sort(key=lambda c: -c["share"])
    return out


def _merge_clusters(clusters, threshold=24.0):
    pairs = [(c["hex"], max(1.0, c["share"] * 1000)) for c in clusters]
    merged = dedupe_colors(pairs, threshold=threshold, limit=8)
    shares = {}
    for c in clusters:
        shares[c["hex"]] = shares.get(c["hex"], 0.0) + c["share"]
    out = []
    for hexc, _w in merged:
        # 归属到最近的原始 cluster
        best = min(clusters, key=lambda c: abs(_dist(c["hex"], hexc)))
        s = sum(v for k, v in shares.items() if _dist(k, hexc) <= threshold)
        out.append({"hex": hexc, "share": round(float(s), 4), "sat": round(_saturation(hexc), 3)})
    out.sort(key=lambda c: -c["share"])
    return out


def _dist(a, b):
    x, y = hex_to_rgb(a), hex_to_rgb(b)
    return float(np.sqrt(sum((x[i] - y[i]) ** 2 for i in range(3))))


# --------------------------------------------------------------------------- #
# 结构检测：标题带 / 边距 / 左右结构
# --------------------------------------------------------------------------- #

def _analyze_structure(img: Image.Image, palette):
    """→ dict(title_band=(y0,y1)_ratio, left_margin_ratio, right_band, has_sidebar)"""
    gray = np.asarray(img.convert("L"), dtype=np.float64) / 255.0
    h, w = gray.shape
    bg = palette["bg"]
    bg_l = sum(hex_to_rgb(bg)) / 3 / 255.0
    # 对比度强度图：离背景越远越"有内容"
    strength = np.abs(gray - bg_l)
    strength[strength < 0.10] = 0.0

    row = strength.sum(axis=1) / max(1, w)     # 每行的平均"墨量"
    col = strength.sum(axis=0) / max(1, h)

    # --- 标题带：找连续高能量行里最靠上的一条 ---
    thr = row.mean() + row.std() * 0.75
    bands = []
    i = 0
    while i < h:
        if row[i] >= thr:
            j = i
            while j < h and row[j] >= thr * 0.6:
                j += 1
            if j - i >= max(4, h * 0.01):
                bands.append((i, j, float(row[i:j].mean())))
            i = j
        else:
            i += 1
    title_band = None
    if bands:
        # 优先取上半区能量最高者；没有就取全图最高
        upper = [b for b in bands if b[1] <= h * 0.72]
        pool = upper or bands
        best = max(pool, key=lambda b: b[2] * (b[1] - b[0]) ** 0.5)
        title_band = (best[0] / h, best[1] / h)

    # --- 左右边距：列投影的空白带 ---
    col_thr = col.mean() * 0.35
    def margin(side):
        rng = range(w) if side == "left" else range(w - 1, -1, -1)
        n = 0
        for x in rng:
            if col[x] > col_thr:
                break
            n += 1
        return n / w
    left = margin("left")
    right = margin("right")

    # --- 左右结构：右侧 40% 区域能量是否显著高于左侧 ---
    third = int(w * 0.42)
    left_e = float(strength[:, :third].mean())
    right_e = float(strength[:, -third:].mean())
    has_sidebar = right_e > left_e * 1.45 and right_e > 0.03

    return {"title_band": title_band, "left_margin": left, "right_margin": right,
            "left_energy": round(left_e, 4), "right_energy": round(right_e, 4),
            "has_sidebar": has_sidebar}


def _choose_archetype(struct):
    band = struct["title_band"]
    if struct["has_sidebar"]:
        return "split"
    if band:
        y0, y1 = band
        center_y = (y0 + y1) / 2
        if 0.34 <= center_y <= 0.62 and struct["left_margin"] > 0.10:
            return "centered-hero"
        if center_y < 0.30:
            return "banded"
    if struct["left_margin"] > 0.02:
        return "left-editorial"
    return "centered-hero"


# --------------------------------------------------------------------------- #
# 推断调色板
# --------------------------------------------------------------------------- #

def _infer_palette(clusters):
    if not clusters:
        raise ValueError("图像主色提取失败（图片可能为空）")
    clusters = sorted(clusters, key=lambda c: -c["share"])
    bg = clusters[0]["hex"]
    dark = is_dark(bg)
    rest = [c for c in clusters if c["hex"] != bg and c["share"] > 0.004]
    if not rest:
        rest = [{"hex": shift(bg, 0.9 if dark else -0.85), "share": 0.02, "sat": 0.1}]

    # accent：饱和度 × 占比打分最高
    def score(c):
        return c["sat"] * (0.45 + 0.55 * min(1.0, c["share"] * 4))

    # fg 先算出来，避免 accent 与 fg 撞色
    def _fg_score(c):
        return contrast_ratio(bg, c["hex"]) * 1.0 - c["sat"] * 0.8

    _by_fg = sorted([c for c in clusters if c["hex"] != bg], key=lambda c: -_fg_score(c))
    _fg_guess = _by_fg[0]["hex"] if _by_fg else readable_on(bg)

    acc_pool = [c for c in rest if _dist(c["hex"], _fg_guess) > 55 and c["sat"] >= 0.2]
    by_acc = sorted(acc_pool or rest, key=lambda c: -score(c))
    accent = by_acc[0]["hex"]
    accent2_c = None
    for c in by_acc[1:]:
        if _dist(c["hex"], accent) > 45:
            accent2_c = c["hex"]
            break
    accent2 = accent2_c or shift(accent, -0.3 if dark else 0.3)

    # fg：与 bg 对比度最高、且饱和度低（正文色）
    def fg_score(c):
        return contrast_ratio(bg, c["hex"]) * 1.0 - c["sat"] * 0.8

    by_fg = sorted([c for c in clusters if c["hex"] != bg], key=lambda c: -fg_score(c))
    fg = by_fg[0]["hex"] if by_fg else readable_on(bg)
    if contrast_ratio(bg, fg) < 4.5:
        cands = [c["hex"] for c in clusters if contrast_ratio(bg, c["hex"]) >= 4.5]
        fg = max(cands, key=lambda c: contrast_ratio(bg, c)) if cands else readable_on(bg)
    if contrast_ratio(bg, fg) < 4.5:
        fg = "#FFFFFF" if contrast_ratio(bg, "#FFFFFF") >= contrast_ratio(bg, "#111111") else "#111111"

    # muted：正文次要色，对比度 4.5~9
    muted = None
    for step in (0.62, 0.70, 0.78, 0.86):
        c = mix(bg, fg, step)
        if contrast_ratio(bg, c) >= 4.5:
            muted = c
            break
    if muted is None:
        muted = mix(bg, fg, 0.88)

    # surface：比 bg 略亮/略暗的卡片色
    cands = [c["hex"] for c in clusters
             if c["hex"] not in (bg, fg, accent) and _dist(c["hex"], bg) > 8
             and c["sat"] <= 0.45 and 1.03 <= contrast_ratio(bg, c["hex"]) <= 4.4]
    surface = (min(cands, key=lambda c: contrast_ratio(bg, c)) if cands
               else mix(bg, fg, 0.10 if dark else 0.06))
    if _dist(surface, bg) < 8:
        surface = mix(bg, fg, 0.10 if dark else 0.06)

    return {"bg": bg, "surface": surface, "fg": fg, "muted": muted,
            "accent": accent, "accent2": accent2}, dark


def _infer_fonts(palette, struct):
    band = struct["title_band"]
    title_h_in = max(0.9, (band[1] - band[0]) * 7.5) if band else 1.4
    title_size = max(28.0, min(54.0, title_h_in * 72 * 0.62))
    return {
        "title": {"family": "PingFang SC", "size": round(title_size, 1), "bold": True,
                  "color": palette["fg"]},
        "subtitle": {"family": "PingFang SC", "size": round(title_size * 0.45, 1),
                     "bold": False, "color": palette["muted"]},
        "body": {"family": "PingFang SC", "size": round(max(14, title_size * 0.36), 1),
                 "bold": False, "color": palette["fg"]},
        "caption": {"family": "PingFang SC", "size": round(max(10, title_size * 0.24), 1),
                    "bold": False, "color": palette["muted"]},
    }


# --------------------------------------------------------------------------- #
# 版式
# --------------------------------------------------------------------------- #

def _scaled(rect, W, H, base_w=13.333, base_h=7.5):
    sx, sy = W / base_w, H / base_h
    return {k: round(v * (sx if k in ("x", "w") else sy), 3) for k, v in rect.items()}


def _layouts_from_archetype(name, arch, palette, fonts, canvas, struct):
    from skills.ppt import layouts as L

    W, H = canvas["width_in"], canvas["height_in"]
    bg, fg, muted = palette["bg"], palette["fg"], palette["muted"]
    accent, accent2, surface = palette["accent"], palette["accent2"], palette["surface"]
    dark = is_dark(bg)
    rule = mix(bg, fg, 0.16)
    M = round(W * max(0.055, min(0.11, struct["left_margin"] + 0.035)), 3)
    R = W - M
    CW = R - M

    title = _scaled(arch["title"], W, H)
    subtitle = _scaled(arch["subtitle"], W, H)
    align = arch["align"]

    cover = []
    section = []
    content = []
    data = []
    quote = []
    end = []

    # ---------- cover ----------
    if name == "split":
        cover.append(L.rect(W * 0.52, 0, W * 0.48, H, fill=surface))
        cover.append(L.rect(W * 0.52, H * 0.60, W * 0.48, H * 0.40, fill=mix(surface, accent, 0.22)))
        cover.append(L.ellipse(W * 0.60, H * 0.12, 2.6, 2.6, fill=mix(surface, accent, 0.40)))
        cover.append(L.rect(W * 0.60, H * 0.52, 2.9, 0.55, fill=accent))
    elif name == "banded":
        cover.append(L.rect(0, H * 0.20, W, H * 0.30, fill=surface))
        cover.append(L.rect(0, H * 0.50, W, 0.10, fill=accent))
        cover.append(L.rect(M, H * 0.80, 1.4, 0.09, fill=accent2))
    elif name == "centered-hero":
        cover.append(L.ellipse(W / 2 - 2.0, H * 0.06, 4.0, 4.0, fill=mix(bg, accent, 0.10)))
        cover.append(L.rect(W / 2 - 0.6, H * 0.30, 1.2, 0.09, fill=accent))
    else:  # left-editorial
        cover.append(L.rect(M, title["y"] - 0.55, 1.3, 0.09, fill=accent))
        cover.append(L.rect(R - 1.9, H * 0.10, 1.9, H * 0.80, fill=surface))
        cover.append(L.rect(R - 1.9, H * 0.62, 1.9, 0.42, fill=accent))
    cover += [
        L.text_box("title", title["x"], title["y"], title["w"], title["h"], "title", align, "mid", 2),
        L.text_box("subtitle", subtitle["x"], subtitle["y"], subtitle["w"], subtitle["h"],
                   "subtitle", align, "top", 2),
        L.text_box("source", title["x"], H - 1.05, min(CW, 6.0), 0.4, "caption", align, "top", 1),
        L.rect(M, H - 0.03, CW, 0.03, fill=accent),
    ]

    # ---------- section ----------
    section.append(L.rect(0, 0, W, H, fill=surface if name != "split" else bg))
    if name == "split":
        section.append(L.rect(0, 0, W * 0.34, H, fill=surface))
    section.append(L.rect(M, H * 0.345, 1.0, 0.08, fill=accent))
    section += [
        L.text_box("title", M, H * 0.39, CW * 0.9, H * 0.22, "title", "left", "top", 2),
        L.text_box("subtitle", M, H * 0.63, CW * 0.75, H * 0.10, "subtitle", "left", "top", 2),
        L.text_box("page_no", R - 1.2, H - 0.52, 1.2, 0.34, "caption", "right", "top", 1),
    ]

    # ---------- content ----------
    content.append(L.text_box("title", M, 0.45, CW, 0.95, "title", "left", "top", 2))
    content.append(L.text_box("subtitle", M, 1.22, CW * 0.82, 0.42, "subtitle", "left", "top", 1))
    content.append(L.rect(M, 1.68, 1.0, 0.065, fill=accent))
    if name == "split":
        content.append(L.rect(R - 3.4, 2.0, 3.4, 3.9, fill=surface))
        content.append(L.rect(R - 3.4, 2.0, 0.12, 3.9, fill=accent))
        content.append(L.text_box("bullets", M, 2.0, CW - 3.9, H - 3.0, "body", "left", "top"))
    elif name == "banded":
        content.append(L.rect(0, H - 1.35, W, 1.35, fill=surface))
        content.append(L.text_box("bullets", M, 1.95, CW * 0.94, H - 3.7, "body", "left", "top"))
    else:
        content.append(L.text_box("bullets", M, 2.0, CW * (0.86 if name == "left-editorial" else 0.94),
                                  H - 3.0, "body", "left", "top"))
        content.append(L.rect(R - 0.14, 2.0, 0.14, 2.4, fill=mix(bg, accent, 0.45)))
    content += [
        L.line_box(M, H - 0.72, R, H - 0.72, rule, 0.75),
        L.text_box("footer", M, H - 0.60, CW - 1.4, 0.34, "caption", "left", "top", 1),
        L.text_box("page_no", R - 1.2, H - 0.60, 1.2, 0.34, "caption", "right", "top", 1),
    ]

    # ---------- data ----------
    data += [
        L.text_box("title", M, 0.45, CW, 0.95, "title", "left", "top", 2),
        L.rect(M, 1.52, 1.0, 0.065, fill=accent),
        L.rect(M, 1.85, CW, 0.5, fill=surface),
        L.text_box("table", M, 1.85, CW, H - 3.1, "body", "left", "top"),
        L.line_box(M, H - 0.72, R, H - 0.72, rule, 0.75),
        L.text_box("page_no", R - 1.2, H - 0.60, 1.2, 0.34, "caption", "right", "top", 1),
    ]

    # ---------- quote ----------
    quote += [
        L.rect(M, H * 0.22, 0.08, H * 0.46, fill=accent),
        L.text_box("quote", M + 0.42, H * 0.20, CW - 0.6, H * 0.46, "title", "left", "mid", 4,
                   italic=True),
        L.text_box("source", M + 0.42, H * 0.72, CW * 0.6, 0.42, "caption", "left", "top", 1),
        L.text_box("page_no", R - 1.2, H - 0.52, 1.2, 0.34, "caption", "right", "top", 1),
    ]

    # ---------- end ----------
    end.append(L.ellipse(-1.6, H - 2.2, 3.6, 3.6, fill=mix(bg, accent, 0.12)))
    end += [
        L.rect(W / 2 - 0.55, H * 0.33, 1.1, 0.08, fill=accent),
        L.text_box("title", W * 0.15, H * 0.38, W * 0.70, H * 0.20, "title", "center", "top", 1),
        L.text_box("subtitle", W * 0.15, H * 0.60, W * 0.70, H * 0.10, "subtitle", "center", "top", 2),
        L.text_box("page_no", R - 1.2, H - 0.52, 1.2, 0.34, "caption", "right", "top", 1),
    ]

    out = []
    for role, boxes in (("cover", cover), ("section", section), ("content", content),
                        ("data", data), ("quote", quote), ("end", end)):
        out.append({"role": role, "boxes": _clamp(boxes, W, H),
                    "origin": f"archetype:{name}"})
    return out


def _clamp(boxes, W, H):
    """把越界 box 拉回画布内（装饰允许出血，文本必须完全在内）。"""
    for b in boxes:
        if b["kind"] == "line":
            b["x1"] = min(max(b["x1"], 0), W)
            b["x2"] = min(max(b["x2"], 0), W)
            b["y1"] = min(max(b["y1"], 0), H)
            b["y2"] = min(max(b["y2"], 0), H)
            continue
        if b.get("slot") in (None, "decor", "bg"):
            continue
        b["x"] = round(min(max(b["x"], 0.0), W - 0.5), 3)
        b["y"] = round(min(max(b["y"], 0.0), H - 0.3), 3)
        b["w"] = round(min(b["w"], W - b["x"]), 3)
        b["h"] = round(min(b["h"], H - b["y"]), 3)
    return boxes


# --------------------------------------------------------------------------- #
# 主入口
# --------------------------------------------------------------------------- #

def learn_image(path, options=None):
    options = options or {}
    img = _load(path)
    W_px, H_px = img.size
    aspect = W_px / max(1, H_px)
    canvas = {"width_in": 13.333, "height_in": round(13.333 / aspect, 3)}
    if canvas["height_in"] > 9.5:  # 竖图：保持宽度合理
        canvas = {"width_in": round(7.5 * aspect, 3), "height_in": 7.5}

    k = int(options.get("k", 6))
    raw = kmeans_palette(img, k=k, iters=10)
    clusters = _merge_clusters(raw)
    palette, dark = _infer_palette(clusters)
    struct = _analyze_structure(img, palette)
    arch_name = options.get("archetype") or _choose_archetype(struct)
    arch = ARCHETYPES[arch_name]
    fonts = _infer_fonts(palette, struct)

    layouts = _layouts_from_archetype(arch_name, arch, palette, fonts, canvas, struct)
    from skills.ppt.layouts import ensure_layouts
    margins = {"left": round(canvas["width_in"] * max(0.055, min(0.11, struct["left_margin"] + 0.035)), 3),
               "right": 0.0}
    margins["right"] = margins["left"]
    layouts, notes = ensure_layouts(layouts, palette, fonts, canvas, margins,
                                    decor_style="band" if arch_name == "banded" else "geo")

    spec = {
        "kind": "ppt-style",
        "name": options.get("name") or "camera",
        "canvas": canvas,
        "palette": palette,
        "fonts": fonts,
        "layouts": layouts,
        "decor": {"style": "band" if arch_name == "banded" else ("geo" if dark else "band"),
                  "ops": [f"archetype:{arch_name}"],
                  "archetype": arch_name, "archetype_desc": arch["desc"],
                  "has_sidebar": struct["has_sidebar"]},
        "bullet": {"char": "•", "indent_in": 0.28, "space_after_pt": 8},
        "table": {"header_fill": palette["accent"], "header_fg": palette["bg"],
                  "border": mix(palette["bg"], palette["fg"], 0.22),
                  "row_fill": palette["surface"], "font_size": None},
        "footer": {"text": "© {year} {company}", "show_page_number": True},
        "margins": margins,
        "source": {"type": "image", "file": rel_path(path),
                   "size_px": [W_px, H_px], "aspect": round(aspect, 4)},
        "meta": {
            "theme": "dark" if dark else "light",
            "archetype": arch_name,
            "title_band": [round(v, 3) for v in struct["title_band"]] if struct["title_band"] else None,
            "left_margin_ratio": round(struct["left_margin"], 4),
            "palette_share": [{"hex": c["hex"], "share": round(c["share"], 4),
                               "sat": c["sat"]} for c in clusters],
            "k": k,
            "learn_notes": notes,
        },
    }
    return spec
