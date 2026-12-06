"""演示素材生成 —— 程序化"设计过"的源 PPT 与图片截图。

source_dark.pptx：深色 + 网格背景 + 荧光绿强调的 6 页 deck（被"拍摄"的源）
source_light.png：浅色杂志风幻灯片截图（被"拍照"的源）
"""
from __future__ import annotations

from pathlib import Path

from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Emu, Inches, Pt

from skills.ppt.ooxml import cell_border, no_shadow, no_table_style

EMU_IN = 914400
BG = "0B1020"
SURFACE = "151B2E"
FG = "FFFFFF"
MUTED = "9AA4B2"
ACCENT = "3DDC97"
ACCENT2 = "FF6B6B"
GRID = "1B2338"


def _rgb(h):
    return RGBColor.from_string(h)


def _box(slide, x, y, w, h, kind=MSO_SHAPE.RECTANGLE, fill=None, line=None, line_w=0.75):
    shp = slide.shapes.add_shape(kind, Inches(x), Inches(y), Inches(w), Inches(h))
    no_shadow(shp)
    if fill:
        shp.fill.solid()
        shp.fill.fore_color.rgb = _rgb(fill)
    else:
        shp.fill.background()
    if line:
        shp.line.color.rgb = _rgb(line)
        shp.line.width = Pt(line_w)
    else:
        shp.line.fill.background()
    shp.text_frame.text = ""
    return shp


def _text(slide, x, y, w, h, runs, *, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP,
          spacing_pt=0.0):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = Inches(0.02)
    tf.margin_right = Inches(0.02)
    tf.vertical_anchor = anchor
    first = True
    for spec in runs:
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        p.alignment = align
        if spacing_pt:
            p.space_after = Pt(spacing_pt)
        run = p.add_run()
        run.text = spec["text"]
        run.font.name = "PingFang SC"
        run.font.size = Pt(spec.get("size", 16))
        run.font.bold = bool(spec.get("bold"))
        run.font.color.rgb = _rgb(spec.get("color", FG))
    return tb


def _grid_bg(slide, W, H):
    _box(slide, 0, 0, W, H, fill=BG)
    for i in range(1, 8):
        x = W * i / 8
        _box(slide, x, 0, 0.008, H, fill=GRID)
    for j in range(1, 5):
        y = H * j / 5
        _box(slide, 0, y, W, 0.008, fill=GRID)


def build_source_dark(path):
    prs = Presentation()
    W, H = 13.333, 7.5
    prs.slide_width = Inches(W)
    prs.slide_height = Inches(H)
    blank = prs.slide_layouts[6]

    # ---- 1. cover ----
    s = prs.slides.add_slide(blank)
    _grid_bg(s, W, H)
    _box(s, 9.3, -1.6, 5.2, 5.2, MSO_SHAPE.OVAL, fill="11281F")
    _box(s, 0.75, 2.05, 1.45, 0.10, fill=ACCENT)
    _text(s, 0.72, 2.35, 8.6, 1.85, [
        {"text": "THE NEXT LAYER", "size": 54, "bold": True, "color": FG},
        {"text": "把算力变成现金流", "size": 54, "bold": True, "color": FG},
    ], anchor=MSO_ANCHOR.TOP)
    _text(s, 0.75, 4.55, 7.4, 0.85, [
        {"text": "2025 年度产品战略 · 内部发布", "size": 20, "color": MUTED}])
    _text(s, 0.75, 6.35, 6.0, 0.35, [{"text": "CONFIDENTIAL · 2025.03", "size": 11, "color": "6B7688"}])
    _box(s, 0.75, 7.15, 11.8, 0.02, fill="232C42")

    # ---- 2. section ----
    s = prs.slides.add_slide(blank)
    _grid_bg(s, W, H)
    _box(s, 1.35, 2.85, 1.0, 0.085, fill=ACCENT)
    _text(s, 1.33, 3.12, 9.0, 1.0, [{"text": "01 / 增长引擎", "size": 44, "bold": True, "color": FG}])
    _text(s, 1.35, 4.35, 8.0, 0.5, [{"text": "从工具到平台的三级跳", "size": 20, "color": MUTED}])
    _text(s, 11.5, 6.75, 1.2, 0.34, [{"text": "02", "size": 11, "color": MUTED}], align=PP_ALIGN.RIGHT)

    # ---- 3. content（标题 + 4 bullets） ----
    s = prs.slides.add_slide(blank)
    _grid_bg(s, W, H)
    _text(s, 0.75, 0.52, 11.8, 0.9, [{"text": "增长引擎：三条主线", "size": 34, "bold": True, "color": FG}])
    _box(s, 0.75, 1.52, 1.0, 0.065, fill=ACCENT)
    items = [
        ("算力即服务", "GPU 池化后按小时计费，毛利 62%"),
        ("行业模型", "金融/医疗两个垂直模型已签约 14 家"),
        ("推理加速", "自研 KV-Cache 复用，成本下降 47%"),
        ("渠道网络", "与 6 家云厂商完成联合售卖"),
    ]
    y = 2.05
    for i, (title, desc) in enumerate(items, 1):
        _text(s, 0.78, y, 0.6, 0.5, [{"text": f"{i:02d}", "size": 15, "bold": True, "color": ACCENT}])
        _text(s, 1.45, y - 0.03, 7.4, 0.42, [{"text": title, "size": 19, "bold": True, "color": FG}])
        _text(s, 1.45, y + 0.36, 9.6, 0.40, [{"text": desc, "size": 14, "color": MUTED}])
        y += 1.12
    _box(s, 0.75, 6.85, 11.8, 0.02, fill="232C42")
    _text(s, 0.75, 6.98, 8.0, 0.34, [{"text": "agent-office · 2025 战略", "size": 11, "color": "6B7688"}])
    _text(s, 11.5, 6.98, 1.2, 0.34, [{"text": "03", "size": 11, "color": MUTED}], align=PP_ALIGN.RIGHT)

    # ---- 4. KPI ----
    s = prs.slides.add_slide(blank)
    _grid_bg(s, W, H)
    _text(s, 0.75, 0.52, 11.8, 0.9, [{"text": "关键指标", "size": 34, "bold": True, "color": FG}])
    _box(s, 0.75, 1.52, 1.0, 0.065, fill=ACCENT)
    kpis = [("¥ 8.4 亿", "年度营收"), ("62.3%", "算力业务毛利"), ("1,240 家", "付费客户"), ("47%", "推理成本下降")]
    x = 0.75
    cw, gap = 2.85, 0.28
    for value, label in kpis:
        _box(s, x, 2.25, cw, 2.35, MSO_SHAPE.ROUNDED_RECTANGLE, fill=SURFACE)
        _box(s, x, 2.25, 0.055, 2.35, fill=ACCENT)
        _text(s, x + 0.22, 2.62, cw - 0.4, 0.95, [{"text": value, "size": 38, "bold": True, "color": ACCENT}])
        _text(s, x + 0.22, 3.62, cw - 0.4, 0.5, [{"text": label, "size": 14, "color": MUTED}])
        x += cw + gap
    _text(s, 0.78, 5.05, 11.6, 0.9, [
        {"text": "口径：2025 财年合并报表；算力业务含 GPU 租赁与推理 API。", "size": 12, "color": "6B7688"}])
    _box(s, 0.75, 6.85, 11.8, 0.02, fill="232C42")
    _text(s, 11.5, 6.98, 1.2, 0.34, [{"text": "04", "size": 11, "color": MUTED}], align=PP_ALIGN.RIGHT)

    # ---- 5. table ----
    s = prs.slides.add_slide(blank)
    _grid_bg(s, W, H)
    _text(s, 0.75, 0.52, 11.8, 0.9, [{"text": "分季度经营数据", "size": 34, "bold": True, "color": FG}])
    _box(s, 0.75, 1.52, 1.0, 0.065, fill=ACCENT)
    rows = [["季度", "营收（亿）", "毛利率", "客户数"],
            ["Q1", "1.62", "58.1%", "320"],
            ["Q2", "1.95", "60.4%", "510"],
            ["Q3", "2.28", "62.9%", "760"],
            ["Q4", "2.55", "64.2%", "1,240"]]
    shape = s.shapes.add_table(len(rows), 4, Inches(0.75), Inches(2.15), Inches(11.8), Inches(3.0))
    table = shape.table
    no_table_style(shape)
    for c, w in enumerate([2.2, 3.2, 3.2, 3.2]):
        table.columns[c].width = Inches(w)
    for r, row in enumerate(rows):
        table.rows[r].height = Inches(0.6)
        for c, val in enumerate(row):
            cell = table.cell(r, c)
            cell.fill.solid()
            cell.fill.fore_color.rgb = _rgb(ACCENT if r == 0 else (SURFACE if r % 2 else "101726"))
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.margin_left = Inches(0.14)
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT
            run = p.add_run()
            run.text = val
            run.font.name = "PingFang SC"
            run.font.size = Pt(15)
            run.font.bold = r == 0
            run.font.color.rgb = _rgb(BG if r == 0 else (FG if c == 0 else MUTED))
            cell_border(cell, "2A3550", 0.75)
    _text(s, 11.5, 6.98, 1.2, 0.34, [{"text": "05", "size": 11, "color": MUTED}], align=PP_ALIGN.RIGHT)

    # ---- 6. end ----
    s = prs.slides.add_slide(blank)
    _grid_bg(s, W, H)
    _box(s, -1.9, 4.4, 4.2, 4.2, MSO_SHAPE.OVAL, fill="132A24")
    _box(s, 6.12, 2.62, 1.1, 0.085, fill=ACCENT)
    _text(s, 2.0, 2.92, 9.3, 1.1, [{"text": "谢谢", "size": 48, "bold": True, "color": FG}],
          align=PP_ALIGN.CENTER)
    _text(s, 2.0, 4.25, 9.3, 0.55, [{"text": "Q & A · strategy@agent-office.dev", "size": 20, "color": MUTED}],
          align=PP_ALIGN.CENTER)

    out = Path(path)
    out.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out))
    return out


# --------------------------------------------------------------------------- #
# 浅色杂志风截图
# --------------------------------------------------------------------------- #

def build_source_light(path, w=1600, h=900):
    """米白底 + 深蓝标题块 + 橙色强调条 + 左侧大留白 + 右侧色块。"""
    img = Image.new("RGB", (w, h), (246, 241, 231))       # 米白 #F6F1E7
    d = ImageDraw.Draw(img)
    NAVY = (20, 33, 61)      # #14213D
    ORANGE = (231, 111, 81)  # #E76F51
    SAND = (232, 223, 205)
    INK = (34, 40, 49)

    # 右侧色块（大留白在左）
    d.rectangle([int(w * 0.655), 0, w, h], fill=NAVY)
    d.rectangle([int(w * 0.655), int(h * 0.60), w, h], fill=(28, 46, 84))
    d.rectangle([int(w * 0.655), 0, int(w * 0.668), h], fill=ORANGE)
    # 右块上的装饰圆
    d.ellipse([int(w * 0.70), int(h * 0.14), int(w * 0.86), int(h * 0.14) + int(w * 0.16)],
              outline=(243, 235, 222), width=6)
    d.ellipse([int(w * 0.76), int(h * 0.30), int(w * 0.94), int(h * 0.30) + int(w * 0.18)],
              fill=(35, 55, 96))

    # 左侧：橙色强调条 + 标题块
    x0 = int(w * 0.075)
    d.rectangle([x0, int(h * 0.245), x0 + 96, int(h * 0.245) + 10], fill=ORANGE)
    # 大标题（方块字模拟，无需字体）
    def block_text(x, y, n_chars, size, color, gap=None, thick=None):
        gap = gap or int(size * 0.32)
        thick = thick or int(size * 0.20)
        step = (thick + gap) if False else int(size * 1.0)
        for i in range(n_chars):
            bx = x + i * step
            d.rectangle([bx, y, bx + int(size * 0.78), y + thick], fill=color)
            d.rectangle([bx, y + thick + gap, bx + int(size * 0.78), y + thick * 2 + gap], fill=color)
            d.rectangle([bx + int(size * 0.30), y, bx + int(size * 0.46), y + int(size * 1.05)], fill=color)
        return y + int(size * 1.05)

    y = int(h * 0.30)
    # 3 行标题条（模拟粗体汉字/西文的墨迹量），宽度不等
    widths = [0.44, 0.365, 0.28]
    for i, frac in enumerate(widths):
        d.rectangle([x0, y, x0 + int(w * frac), y + int(h * 0.072)], fill=INK)
        y += int(h * 0.115)
    # 副标题
    d.rectangle([x0, y + int(h * 0.02), x0 + int(w * 0.30), y + int(h * 0.02) + 14], fill=(120, 114, 104))
    d.rectangle([x0, y + int(h * 0.02) + 30, x0 + int(w * 0.24), y + int(h * 0.02) + 44], fill=(120, 114, 104))

    # 底部：细线 + 页码位
    d.rectangle([x0, int(h * 0.855), int(w * 0.60), int(h * 0.855) + 3], fill=(206, 198, 184))
    d.rectangle([x0, int(h * 0.885), x0 + 150, int(h * 0.885) + 12], fill=(160, 152, 140))

    out = Path(path)
    out.parent.mkdir(parents=True, exist_ok=True)
    img.save(str(out))
    return out
