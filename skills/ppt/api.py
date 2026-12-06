"""PPT 技能公共 API（契约见 CONTRACT.md 第 2 节）。

    learn(source_path, name, options=None) -> dict      # .pptx / .png|.jpg → spec
    build(spec, outline_md_or_dict, out_path, options)   # spec + 大纲 → pptx
    outline(text, title=None) -> dict                   # 文本 → 大纲 dict
    preview(spec, out_png) -> str                       # cover 版式缩略图
    demo(dir) -> dict                                   # 端到端演示
"""
from __future__ import annotations

import re
import sys
from pathlib import Path

from core.util import (SkillStore, char_len, contrast_ratio, hex_to_rgb, mix,
                       outline_from_text, parse_outline)

PPT_EXTS = (".pptx", ".pptm")
IMG_EXTS = (".png", ".jpg", ".jpeg", ".webp", ".bmp")


def _log(msg):
    print(msg, file=sys.stderr)


# --------------------------------------------------------------------------- #
# learn
# --------------------------------------------------------------------------- #

def learn(source_path: str, name: str, options: dict | None = None) -> dict:
    """从一个 pptx 或图片里"拍"下风格，产出并保存 spec。"""
    path = Path(source_path)
    if not path.exists():
        raise ValueError(f"源文件不存在: {source_path}")
    options = dict(options or {})
    options.setdefault("name", name)
    suffix = path.suffix.lower()

    if suffix in PPT_EXTS:
        from skills.ppt.learn_pptx import learn_pptx
        spec = learn_pptx(path, options)
    elif suffix in IMG_EXTS:
        from skills.ppt.learn_image import learn_image
        spec = learn_image(path, options)
    else:
        raise ValueError(f"不支持的源类型 {suffix}，只支持 pptx / png / jpg")

    spec["name"] = name
    spec["title"] = name
    spec["version"] = 1
    roles = [l["role"] for l in spec.get("layouts") or []]
    for must in ("cover", "content", "section", "end"):
        if must not in roles:
            raise ValueError(f"内部错误：生成的 spec 缺 role={must}")
    SkillStore().save("ppt", name, spec)
    _log(f"[ppt] 学到风格 {name}: {spec['source']['type']} "
         f"palette={ {k: spec['palette'][k] for k in ('bg','fg','accent','accent2')} }")
    return spec


# --------------------------------------------------------------------------- #
# outline
# --------------------------------------------------------------------------- #

def outline(text: str, title: str | None = None) -> dict:
    """文本 → 大纲 dict。有 markdown 结构走 parse_outline，纯散文走 outline_from_text。"""
    if not isinstance(text, str):
        raise ValueError("outline() 需要字符串")
    if not text.strip():
        raise ValueError("大纲文本为空")
    has_structure = bool(re.search(r"^\s*#{1,3}\s+\S", text, re.M) or
                         re.search(r"^\s*[-*+•]\s+\S", text, re.M) or
                         re.search(r"^\s*\|.+\|\s*$", text, re.M))
    if has_structure:
        deck = parse_outline(text)
        if title:
            deck["title"] = title
        if not deck.get("title"):
            deck["title"] = (deck.get("sections") or [{}])[0].get("heading") or (title or "Untitled")
        return deck
    return outline_from_text(text, title)


def _as_deck(outline_md_or_dict, options=None) -> dict:
    options = options or {}
    if isinstance(outline_md_or_dict, dict):
        deck = _deep_copy(outline_md_or_dict)
        # 兼容 {"outline": ...} / 纯 sections 列表
        if "sections" not in deck and isinstance(deck.get("outline"), (dict, str)):
            return _as_deck(deck["outline"], options)
        deck.setdefault("sections", [])
        deck.setdefault("title", options.get("title") or "Untitled")
        deck.setdefault("subtitle", "")
        return deck
    if isinstance(outline_md_or_dict, (list, tuple)):
        return {"title": options.get("title") or "Untitled", "subtitle": "",
                "sections": list(outline_md_or_dict)}
    if isinstance(outline_md_or_dict, str):
        return outline(outline_md_or_dict, options.get("title"))
    raise ValueError(f"大纲类型不支持: {type(outline_md_or_dict).__name__}")


def _deep_copy(obj):
    import json
    return json.loads(json.dumps(obj, ensure_ascii=False))


# --------------------------------------------------------------------------- #
# build
# --------------------------------------------------------------------------- #

def build(spec: dict, outline_md_or_dict, out_path: str,
          options: dict | None = None) -> dict:
    """按 spec 的风格把大纲渲染成 pptx。"""
    if not isinstance(spec, dict) or "palette" not in spec:
        raise ValueError("build() 的 spec 必须是 learn() 产出的 dict（含 palette）")
    from skills.ppt.render import render
    options = dict(options or {})
    deck = _as_deck(outline_md_or_dict, options)
    report = render(spec, deck, out_path, options)
    _log(f"[ppt] 生成 {out_path}: {report['slides']} 页, "
         f"layouts={report['layouts_used']}, warnings={len(report['warnings'])}")
    return report


# --------------------------------------------------------------------------- #
# preview（PIL 缩略图）
# --------------------------------------------------------------------------- #

def preview(spec: dict, out_png: str, role: str = "cover", scale: float = 90.0) -> str:
    """把 spec 某个 role 的版式画成 PNG 缩略图（能看出配色与构图即可）。"""
    from PIL import Image, ImageDraw

    canvas = spec.get("canvas") or {"width_in": 13.333, "height_in": 7.5}
    W = float(canvas.get("width_in", 13.333))
    H = float(canvas.get("height_in", 7.5))
    px = lambda v: int(round(v * scale))  # noqa: E731
    img = Image.new("RGB", (px(W), px(H)), hex_to_rgb((spec.get("palette") or {}).get("bg", "#FFFFFF")))
    d = ImageDraw.Draw(img)
    lay = next((l for l in spec.get("layouts") or [] if l.get("role") == role), None)
    if lay is None:
        lay = (spec.get("layouts") or [{"boxes": []}])[0]

    def draw_box(b):
        kind = b.get("kind")
        if kind == "line":
            d.line([px(b["x1"]), px(b["y1"]), px(b["x2"]), px(b["y2"])],
                   fill=hex_to_rgb(b.get("color", "#CCCCCC")),
                   width=max(1, px(float(b.get("width", 1)) / 72.0)))
            return
        x, y = b.get("x", 0), b.get("y", 0)
        w, h = b.get("w", 0), b.get("h", 0)
        box = [px(x), px(y), px(x + w), px(y + h)]
        fill = hex_to_rgb(b["fill"]) if b.get("fill") else None
        outline = hex_to_rgb(b["line_color"]) if b.get("line_color") else None
        if kind == "ellipse":
            d.ellipse(box, fill=fill, outline=outline)
        elif kind == "rounded":
            try:
                d.rounded_rectangle(box, radius=px(max(0.02, float(b.get("radius") or 0.08))),
                                    fill=fill, outline=outline)
            except Exception:
                d.rectangle(box, fill=fill, outline=outline)
        else:
            d.rectangle(box, fill=fill, outline=outline)

    # 1. 底层装饰（非文本）
    for b in lay.get("boxes", []):
        if b.get("kind") in ("rect", "rounded", "ellipse", "line"):
            draw_box(b)
    # 2. 文本槽：画墨条模拟文字行
    fonts = spec.get("fonts") or {}
    for b in lay.get("boxes", []):
        slot = b.get("slot")
        if b.get("kind") != "text" or not slot or slot in ("bg", "decor"):
            continue
        role_font = b.get("font") or ("title" if slot == "title" else "body")
        fs = float((fonts.get(role_font) or {}).get("size") or 16)
        color = hex_to_rgb((fonts.get(role_font) or {}).get("color")
                           or (spec.get("palette") or {}).get("fg", "#000000"))
        line_h = px(min(fs * 1.35 / 72.0, b.get("h", 1) * 0.9))
        n_lines = 2 if slot in ("title", "quote") else 1
        if slot == "bullets":
            n_lines = 3
        lx = px(b["x"] + 0.06)
        ly = px(b["y"] + 0.05)
        maxw = px(b["w"] - 0.12)
        for i in range(n_lines):
            frac = [0.92, 0.78, 0.6, 0.45][min(i, 3)]
            if ly + line_h > px(b["y"] + b["h"]):
                break
            d.rectangle([lx, ly, lx + int(maxw * frac), ly + max(2, line_h - 2)], fill=color)
            ly += line_h + max(2, px(0.04))
    out = Path(out_png)
    out.parent.mkdir(parents=True, exist_ok=True)
    img.save(str(out))
    _log(f"[ppt] 预览图 {out} ({img.width}×{img.height})")
    return str(out)


# --------------------------------------------------------------------------- #
# 自检：重新打开 pptx，统计 shape / 字号 / 溢出
# --------------------------------------------------------------------------- #

def audit_pptx(path: str, spec: dict | None = None) -> dict:
    """重新打开生成的 pptx 做体检：页数、每页 shape 数、字号范围、是否溢出。"""
    from pptx import Presentation
    from pptx.util import Emu

    from skills.ppt.render import fit_size

    prs = Presentation(str(path))
    EMU_IN = 914400.0
    pages = []
    total_overflow = 0
    total_shapes = 0
    for i, slide in enumerate(prs.slides, 1):
        sizes = []
        shapes = 0
        texts = 0
        overflows = []
        for sh in slide.shapes:
            shapes += 1
            if not getattr(sh, "has_text_frame", False):
                continue
            raw = sh.text_frame.text or ""
            if not raw.strip():
                continue
            texts += 1
            w_in = (sh.width or 0) / EMU_IN
            h_in = (sh.height or 0) / EMU_IN
            run_sizes = []
            for p in sh.text_frame.paragraphs:
                for r in p.runs:
                    if r.font.size is not None:
                        run_sizes.append(float(r.font.size.pt))
            if not run_sizes:
                continue
            sizes.extend(run_sizes)
            fs = max(run_sizes)
            # 与渲染器完全同一套估算：给定当前字号，判断是否还装得下
            _fit, need_lines, over = fit_size([raw], w_in, h_in, fs, min_pt=fs - 0.01)
            avail_lines = (h_in - 0.06) / max(0.001, fs * 1.35 / 72.0)
            if over:
                overflows.append({"text": raw[:24], "need_lines": need_lines,
                                  "avail_lines": round(avail_lines, 2), "size_pt": fs,
                                  "box_in": [round(w_in, 2), round(h_in, 2)]})
        total_overflow += len(overflows)
        total_shapes += shapes
        pages.append({"slide": i, "shapes": shapes, "text_shapes": texts,
                      "size_min": round(min(sizes), 1) if sizes else None,
                      "size_max": round(max(sizes), 1) if sizes else None,
                      "overflow": overflows})
    result = {"file": str(path), "slides": len(pages), "shapes_total": total_shapes,
              "pages": pages, "overflow_count": total_overflow}
    if spec:
        # 配色命中：生成的文件里出现的颜色集合
        found = set()
        for slide in prs.slides:
            for sh in slide.shapes:
                try:
                    if sh.fill.type is not None and sh.fill.type == 1:
                        found.add("#" + str(sh.fill.fore_color.rgb).upper())
                except Exception:
                    pass
                try:
                    for p in sh.text_frame.paragraphs:
                        for r in p.runs:
                            if r.font.color and r.font.color.rgb is not None:
                                found.add("#" + str(r.font.color.rgb).upper())
                except Exception:
                    pass
        pal = spec.get("palette") or {}
        hit = {k: (v.upper() in found) for k, v in pal.items() if isinstance(v, str)}
        result["palette_hits"] = hit
        result["palette_missing"] = [k for k, ok in hit.items() if not ok]
    return result


# --------------------------------------------------------------------------- #
# demo：端到端
# --------------------------------------------------------------------------- #

BRIEF_MD = """# 相机 PPT · 产品发布会

> 2025 春季产品发布 · 让风格可以被"拍"下来

## 我们解决什么问题

### 从零排版是最大的浪费

- 每份对外材料平均返工 4.6 次，其中 71% 是版式问题
- 设计师 60% 的时间在重复对齐、调字号、统一配色
- 品牌规范文档 38 页，没人愿意读，更没人照着做

::: 这里放一张调研截图，说明返工来源。
注意别念稿，讲一个真实客户的故事。

## 它是怎么工作的

- 拍摄：把任意一份做得好的 PPT 或一张幻灯片截图交给它
- 提取：自动识别配色角色、字体层级、版式骨架与装饰语言
- 复刻：给一段文本大纲，按同一套视觉语言重新排一份

> 风格不是形容词，是一组可测量的数。

## 关键成果

: 版式返工: -68%
: 单份材料耗时: 42 分钟
: 品牌一致率: 96.4%
: 已沉淀风格: 128 套

## 分阶段路线图

| 阶段 | 时间 | 交付 | 覆盖场景 |
| 内测 | 2025 Q1 | 相机 + 渲染 | 对外材料 |
| 公测 | 2025 Q2 | 模板市场 | 内部周报 |
| 正式 | 2025 Q3 | 团队协作 | 全场景 |

::: 强调 Q2 的模板市场，这是增长飞轮。

## 下一步

- 开放「风格市场」，让团队互相借用已验证的视觉语言
- 接入写作技能：文案与版式同源，一次输入两处产出

谢谢 / Q&A
"""


def demo(dir: str = "examples") -> dict:
    """造素材 → 学两个风格 → 生成两份 deck → 自检。"""
    from skills.ppt.demo_assets import build_source_dark, build_source_light

    outdir = Path(dir)
    pptdir = outdir / "ppt"
    pptdir.mkdir(parents=True, exist_ok=True)
    artifacts = []
    checks = []

    src_dark = build_source_dark(pptdir / "source_dark.pptx")
    artifacts.append(str(src_dark))
    src_light = build_source_light(pptdir / "source_light.png")
    artifacts.append(str(src_light))

    brief = pptdir / "brief_demo.md"
    brief.write_text(BRIEF_MD, encoding="utf-8")
    artifacts.append(str(brief))

    dark_spec = learn(str(src_dark), "dark-green")
    checks.append(f"learn(dark-green): type={dark_spec['source']['type']} "
                  f"roles={[l['role'] for l in dark_spec['layouts']]} "
                  f"bg={dark_spec['palette']['bg']} accent={dark_spec['palette']['accent']}")
    light_spec = learn(str(src_light), "magazine-light")
    checks.append(f"learn(magazine-light): archetype={light_spec['meta'].get('archetype')} "
                  f"bg={light_spec['palette']['bg']} fg={light_spec['palette']['fg']} "
                  f"accent={light_spec['palette']['accent']}")

    brief_text = brief.read_text(encoding="utf-8")
    out_dark = pptdir / "out_dark.pptx"
    rep = build(dark_spec, brief_text, str(out_dark))
    artifacts.append(str(out_dark))
    checks.append(f"build(dark-green): {rep['slides']} 页, layouts={rep['layouts_used']}, "
                  f"warnings={len(rep['warnings'])}")
    out_light = pptdir / "out_light.pptx"
    rep2 = build(light_spec, brief_text, str(out_light))
    artifacts.append(str(out_light))
    checks.append(f"build(magazine-light): {rep2['slides']} 页, layouts={rep2['layouts_used']}, "
                  f"warnings={len(rep2['warnings'])}")

    for path, spec, tag in ((out_dark, dark_spec, "dark"), (out_light, light_spec, "light")):
        aud = audit_pptx(str(path), spec)
        assert aud["slides"] >= 6, f"{tag}: 页数异常 {aud['slides']}"
        assert aud["overflow_count"] == 0, (
            f"{tag}: {aud['overflow_count']} 处文字溢出 -> "
            f"{[p['overflow'] for p in aud['pages'] if p['overflow']][:2]}")
        for p in aud["pages"]:
            assert p["size_max"] and p["size_max"] <= 66, f"{tag} p{p['slide']} 字号过大"
            assert p["size_min"] and p["size_min"] >= 9.5, f"{tag} p{p['slide']} 字号过小"
        missing = aud["palette_missing"]
        assert not missing, f"{tag}: 配色未命中 {missing}"
        checks.append(f"audit({tag}): {aud['slides']} 页 / {aud['shapes_total']} shapes / "
                      f"溢出 {aud['overflow_count']} / 配色全命中 {sorted(aud['palette_hits'])}")

    # 预览图（加分项）
    for spec, nm in ((dark_spec, "preview_dark.png"), (light_spec, "preview_light.png")):
        artifacts.append(preview(spec, str(pptdir / nm)))
    checks.append("preview: preview_dark.png / preview_light.png 已生成")

    try:
        from skills.demo import register_ppt  # 可选：接入统一 demo
        register_ppt(artifacts, checks)
    except Exception:
        pass

    return {"artifacts": artifacts, "checks": checks}


if __name__ == "__main__":  # pragma: no cover
    import json
    print(json.dumps(demo("examples"), ensure_ascii=False, indent=2))
