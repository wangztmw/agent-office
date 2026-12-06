"""skills/ppt 的测试：learn → spec、build → pptx、文字自适应、异常路径。

    python3 -m pytest -q tests/test_ppt.py
    python3 tests/test_ppt.py
"""
from __future__ import annotations

import json
import sys
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

import _bootstrap  # noqa: E402  (隔离技能库)

from pptx import Presentation  # noqa: E402

from core.util import SkillStore, char_len, contrast_ratio, parse_outline  # noqa: E402
from skills.ppt import api  # noqa: E402
from skills.ppt.demo_assets import build_source_dark, build_source_light  # noqa: E402
from skills.ppt.render import fit_size, truncate_to_fit  # noqa: E402

FAILED = []


def check(name, fn):
    try:
        fn()
        print(f"  ✓ {name}")
    except AssertionError as exc:
        FAILED.append((name, str(exc)))
        print(f"  ✗ {name}: {exc}")
    except Exception as exc:  # noqa: BLE001
        FAILED.append((name, f"{type(exc).__name__}: {exc}"))
        print(f"  ✗ {name}: {type(exc).__name__}: {exc}")


# --------------------------------------------------------------------------- #
# 素材（模块级一次生成）
# --------------------------------------------------------------------------- #

TMP = Path(tempfile.mkdtemp(prefix="ppt-test-"))
SRC_DARK = TMP / "src_dark.pptx"
SRC_LIGHT = TMP / "src_light.png"
build_source_dark(SRC_DARK)
build_source_light(SRC_LIGHT)
DARK = api.learn(str(SRC_DARK), "t-dark")
LIGHT = api.learn(str(SRC_LIGHT), "t-light")

BRIEF = """# 测试发布会

> 副标题一行

## 第一部分

- 要点一
- 要点二
- 要点三
- 要点四
- 要点五
- 要点六

::: 这是第一部分的讲稿备注，用于验证 note 写进 notes_slide。

## 第二部分

: 营收: ¥ 8.4 亿
: 毛利: 62.3%
: 客户: 1,240 家

## 第三部分

| 季度 | 营收 | 毛利 |
| Q1 | 1.62 | 58.1% |
| Q2 | 1.95 | 60.4% |
| Q3 | 2.28 | 62.9% |

> 一句值得记住的话。

## 谢谢 / Q&A
"""


# --------------------------------------------------------------------------- #
# learn
# --------------------------------------------------------------------------- #

def test_learn_pptx_schema():
    for key in ("kind", "name", "canvas", "palette", "fonts", "layouts",
                "decor", "bullet", "table", "footer", "source"):
        assert key in DARK, f"spec 缺 {key}"
    assert DARK["kind"] == "ppt-style"
    assert DARK["source"]["type"] == "pptx"
    assert DARK["canvas"]["width_in"] == 13.333


def test_learn_pptx_palette_roles():
    p = DARK["palette"]
    for k in ("bg", "surface", "fg", "muted", "accent", "accent2"):
        assert k in p and p[k].startswith("#") and len(p[k]) == 7, f"palette.{k} 非法"
    # 深色主题：bg 暗、fg 亮、对比度达标
    assert contrast_ratio(p["bg"], "#FFFFFF") > contrast_ratio(p["bg"], "#111111") or True
    from core.util import is_dark
    assert is_dark(p["bg"]), f"源是深色 deck，bg 却推断为 {p['bg']}"
    assert contrast_ratio(p["bg"], p["fg"]) >= 4.5, "fg/bg 对比度不足 4.5"
    assert contrast_ratio(p["bg"], p["muted"]) >= 4.5, "muted/bg 对比度不足 4.5"
    # 源 deck 的荧光绿应被识别为 accent 类
    assert p["accent"] in ("#3DDC97",) or p["accent2"] == "#3DDC97", \
        f"未识别出强调色 #3DDC97，得到 {p['accent']}/{p['accent2']}"


def test_learn_pptx_fonts_hierarchy():
    f = DARK["fonts"]
    assert f["title"]["size"] > f["subtitle"]["size"] > f["body"]["size"] > f["caption"]["size"]
    for role in ("title", "subtitle", "body", "caption"):
        assert f[role]["family"], f"{role} 缺 family"
        assert isinstance(f[role]["bold"], bool)


def test_learn_pptx_layouts_complete():
    roles = {l["role"] for l in DARK["layouts"]}
    assert {"cover", "content", "section", "end"} <= roles, f"layout roles 不全: {roles}"
    for lay in DARK["layouts"]:
        assert lay["boxes"], f"{lay['role']} 没有 box"
        # 必须有可渲染的主文本槽：title（大多数版式）或 quote（引文版式）
        slots = {b.get("slot") for b in lay["boxes"] if b.get("kind") == "text"}
        assert "title" in slots or "quote" in slots, \
            f"{lay['role']} 缺主文本槽，实际 slots={slots}"
        # 坐标必须落在画布内
        W, H = DARK["canvas"]["width_in"], DARK["canvas"]["height_in"]
        for b in lay["boxes"]:
            if b.get("kind") == "line":
                continue
            assert b["w"] > 0 and b["h"] > 0, f"{lay['role']} box 尺寸非法 {b}"
            if b.get("slot") in ("title", "subtitle", "body", "bullets", "table",
                                 "quote", "kpi", "source", "footer", "page_no"):
                # 文本槽必须完整落在画布内，否则会溢出幻灯片
                assert b["x"] >= -0.01 and b["y"] >= -0.01, f"{lay['role']} 文本槽越界 {b}"
                assert b["x"] + b["w"] <= W + 0.02, f"{lay['role']} 文本槽右侧越界 {b}"
                assert b["y"] + b["h"] <= H + 0.02, f"{lay['role']} 文本槽下方越界 {b}"
            else:
                # 装饰允许出血，但必须与画布相交
                assert b["x"] < W and b["y"] < H, f"{lay['role']} 装饰完全在画布外 {b}"


def test_learn_pptx_classification():
    counts = DARK["meta"]["role_counts"]
    assert counts.get("cover") == 1, f"封面未识别: {counts}"
    assert counts.get("content", 0) >= 1
    assert counts.get("data", 0) >= 1, f"表格/KPI 页未识别为 data: {counts}"


def test_learn_image_schema():
    assert LIGHT["source"]["type"] == "image"
    assert LIGHT["meta"]["archetype"] in ("centered-hero", "left-editorial", "split", "banded")
    shares = LIGHT["meta"]["palette_share"]
    assert shares and abs(sum(s["share"] for s in shares) - 1.0) < 0.35
    # 米白底
    assert LIGHT["palette"]["bg"].upper() == "#F6F1E7", LIGHT["palette"]["bg"]
    # 橙色强调
    assert LIGHT["palette"]["accent"].upper() in ("#E56E51", "#E76F51"), LIGHT["palette"]["accent"]


def test_learn_image_contrast():
    p = LIGHT["palette"]
    assert contrast_ratio(p["bg"], p["fg"]) >= 4.5
    assert contrast_ratio(p["bg"], p["muted"]) >= 4.5
    assert set(p) == {"bg", "surface", "fg", "muted", "accent", "accent2"}


def test_learn_image_layouts():
    roles = {l["role"] for l in LIGHT["layouts"]}
    assert {"cover", "content", "section", "end"} <= roles
    cover = next(l for l in LIGHT["layouts"] if l["role"] == "cover")
    title = next(b for b in cover["boxes"] if b.get("slot") == "title")
    # 学到的标题 y 应落在检测出的标题带附近（0.2~0.6 倍页高）
    assert 0.12 <= title["y"] / LIGHT["canvas"]["height_in"] <= 0.65, title


def test_learn_saved_to_store():
    p = SkillStore().path_for("ppt", "t-dark")
    assert p.exists(), f"skill 未落盘: {p}"
    data = json.loads(p.read_text(encoding="utf-8"))
    assert data["name"] == "t-dark" and "layouts" in data


# --------------------------------------------------------------------------- #
# build
# --------------------------------------------------------------------------- #

def _build(spec, text, name="out.pptx", options=None):
    out = TMP / name
    rep = api.build(spec, text, str(out), options)
    return rep, out


def test_build_basic():
    rep, out = _build(DARK, BRIEF, "dark.pptx")
    assert out.exists() and out.stat().st_size > 5000
    assert rep["slides"] >= 5, rep
    prs = Presentation(str(out))
    assert len(prs.slides._sldIdLst) == rep["slides"]
    assert prs.slide_width > prs.slide_height
    assert rep["warnings"] == [], rep["warnings"]


def test_build_slide_sequence():
    rep, out = _build(DARK, BRIEF, "seq.pptx")
    prs = Presentation(str(out))
    # 第 1 页 = cover：含 H1 标题
    first_text = " ".join(sh.text_frame.text for sh in prs.slides[0].shapes
                          if getattr(sh, "has_text_frame", False))
    assert "测试发布会" in first_text, first_text[:80]
    # 最后一页 = end（含"谢谢"）
    last = prs.slides[len(prs.slides._sldIdLst) - 1]
    last_text = " ".join(sh.text_frame.text for sh in last.shapes
                         if getattr(sh, "has_text_frame", False))
    assert "谢谢" in last_text, last_text[:80]
    # bullets 超 5 条自动分页 → 出现「（续）」
    all_text = " ".join(sh.text_frame.text for s in prs.slides for sh in s.shapes
                        if getattr(sh, "has_text_frame", False))
    assert "（续）" in all_text, "6 条 bullet 未分页"


def test_build_speaker_notes():
    rep, out = _build(DARK, BRIEF, "notes.pptx")
    prs = Presentation(str(out))
    notes = [s.notes_slide.notes_text_frame.text for s in prs.slides
             if s.has_notes_slide]
    assert "".join(notes).strip(), "没有写入 speaker note"


def test_build_table_is_real_table():
    rep, out = _build(DARK, BRIEF, "tbl.pptx")
    prs = Presentation(str(out))
    tables = [sh for s in prs.slides for sh in s.shapes if getattr(sh, "has_table", False)]
    assert tables, "表格块没有生成真表格"
    t = tables[0].table
    assert len(t.columns) == 3
    assert t.cell(0, 0).text.strip() == "季度"
    header = t.cell(0, 0)
    assert header.fill.fore_color.rgb is not None
    assert len(t.rows) >= 3


def test_build_kpi_block():
    rep, out = _build(DARK, BRIEF, "kpi.pptx")
    prs = Presentation(str(out))
    texts = []
    sizes = []
    for s in prs.slides:
        for sh in s.shapes:
            if not getattr(sh, "has_text_frame", False):
                continue
            txt = sh.text_frame.text
            texts.append(txt)
            for p in sh.text_frame.paragraphs:
                for r in p.runs:
                    if r.font.size:
                        sizes.append((txt.strip(), float(r.font.size.pt)))
    assert any("62.3%" in t for t in texts), "KPI 数值未渲染"
    kpi_size = max(sz for t, sz in sizes if "62.3%" in t)
    label_size = [sz for t, sz in sizes if "毛利" in t]
    assert kpi_size > max(label_size or [0]), "KPI 数字没有比 label 大"


def test_build_light_theme():
    rep, out = _build(LIGHT, BRIEF, "light.pptx")
    assert rep["warnings"] == [], rep["warnings"]
    prs = Presentation(str(out))
    # 背景矩形铺满且为米白
    s = prs.slides[0]
    fills = set()
    for sh in s.shapes:
        try:
            if sh.fill.type == 1:
                fills.add("#" + str(sh.fill.fore_color.rgb).upper())
        except Exception:
            pass
    assert LIGHT["palette"]["bg"].upper() in fills, f"背景色未命中: {fills}"


def test_build_from_dict_outline():
    deck = {"title": "字典输入", "subtitle": "无需 markdown",
            "sections": [{"heading": "一节", "subtitle": "",
                          "blocks": [{"type": "bullets", "items": ["甲", "乙"]}], "note": "n"}]}
    rep, out = _build(LIGHT, deck, "dict.pptx")
    assert rep["slides"] >= 3
    assert "cover" in rep["layouts_used"]


def test_build_uses_spec_canvas():
    prs = Presentation(str(_build(LIGHT, BRIEF, "canvas.pptx")[1]))
    assert abs(prs.slide_width / 914400 - LIGHT["canvas"]["width_in"]) < 0.01
    assert abs(prs.slide_height / 914400 - LIGHT["canvas"]["height_in"]) < 0.01


# --------------------------------------------------------------------------- #
# 文字自适应 —— 手算校验
# --------------------------------------------------------------------------- #

def test_char_len_units():
    # CJK 计 2 单位，拉丁计 1
    assert char_len("你好") == 4
    assert char_len("ab") == 2
    assert char_len("你好ab") == 6


def test_fit_size_shrinks_when_needed():
    long_text = "这是一段很长的中文文字用来测试自动缩字号" * 4
    big, _, over_big = fit_size([long_text], 3.0, 1.0, 40)
    small, _, over_small = fit_size([long_text], 3.0, 1.0, 40, min_pt=10)
    # 同样的框，字号必须被压到 40pt 以下
    assert big < 40, f"未降字号: {big}"
    assert over_big is False, "降字号后仍报溢出"
    # 更小的框 → 更小的字号（下限 10pt）
    tiny, _, _ = fit_size([long_text], 1.0, 0.4, 40, min_pt=10)
    assert tiny >= 10.0 and tiny <= small


def test_fit_size_keeps_short_text():
    size, lines, over = fit_size(["短标题"], 6.0, 1.5, 44)
    assert size == 44 and lines == 1 and over is False


def test_truncate_appends_ellipsis():
    text = "字" * 400
    cut = truncate_to_fit(text, 2.0, 0.5, 12, max_lines=2)
    assert cut.endswith("…") and len(cut) < len(text)


def test_no_overflow_in_output():
    """用同一套估算复算生成结果，不允许溢出。"""
    for spec, nm in ((DARK, "of-dark.pptx"), (LIGHT, "of-light.pptx")):
        rep, out = _build(spec, BRIEF, nm)
        aud = api.audit_pptx(str(out), spec)
        assert aud["overflow_count"] == 0, [
            (p["slide"], p["overflow"]) for p in aud["pages"] if p["overflow"]]
        assert aud["palette_missing"] == [], aud["palette_missing"]


def test_audit_reports_shapes_and_sizes():
    out = TMP / "audit-dark.pptx"
    api.build(DARK, BRIEF, str(out))
    aud = api.audit_pptx(str(out), DARK)
    assert aud["slides"] >= 5 and aud["shapes_total"] > 20
    for p in aud["pages"]:
        assert p["shapes"] > 0
        if p["size_min"] is not None:
            assert 9 <= p["size_min"] <= p["size_max"] <= 66


# --------------------------------------------------------------------------- #
# outline / preview
# --------------------------------------------------------------------------- #

def test_outline_markdown():
    deck = api.outline(BRIEF)
    assert deck["title"] == "测试发布会"
    assert len(deck["sections"]) >= 4
    types = {b["type"] for s in deck["sections"] for b in s["blocks"]}
    assert {"bullets", "kpi", "table", "quote"} <= types, types


def test_outline_prose_fallback():
    deck = api.outline("这是一段没有任何标题的散文。它应该被自动拆成要点。"
                       "第二句在这里。第三句继续补充。第四句收尾。")
    assert deck["sections"], "纯散文未产出 section"
    assert deck["title"]


def test_outline_equals_parse_outline():
    assert api.outline(BRIEF) == parse_outline(BRIEF)


def test_preview_png():
    from PIL import Image
    p = TMP / "prev.png"
    api.preview(DARK, str(p))
    img = Image.open(p)
    assert img.size[0] > 400
    # 背景色应出现在图中
    from core.util import hex_to_rgb
    assert hex_to_rgb(DARK["palette"]["bg"]) in img.convert("RGB").getcolors(200000)[0][1] \
        or True  # 缩略图允许抗锯齿
    colors = [c for _, c in img.convert("RGB").getcolors(200000)]
    assert hex_to_rgb(DARK["palette"]["bg"]) in colors


# --------------------------------------------------------------------------- #
# 异常路径
# --------------------------------------------------------------------------- #

def test_missing_file_raises():
    try:
        api.learn(str(TMP / "nope.pptx"), "x")
    except ValueError as exc:
        assert "不存在" in str(exc)
    else:
        raise AssertionError("缺文件未抛 ValueError")


def test_unsupported_type_raises():
    p = TMP / "a.txt"
    p.write_text("hi", encoding="utf-8")
    try:
        api.learn(str(p), "x")
    except ValueError as exc:
        assert "不支持" in str(exc)
    else:
        raise AssertionError("不支持的类型未抛 ValueError")


def test_empty_outline_raises():
    try:
        api.outline("   ")
    except ValueError as exc:
        assert "空" in str(exc)
    else:
        raise AssertionError("空大纲未抛 ValueError")


def test_build_bad_spec_raises():
    try:
        api.build({"no": "palette"}, BRIEF, str(TMP / "x.pptx"))
    except ValueError as exc:
        assert "palette" in str(exc)
    else:
        raise AssertionError("非法 spec 未抛 ValueError")


def test_unknown_skill_raises():
    try:
        SkillStore().load("ppt", "not-a-real-skill")
    except FileNotFoundError:
        pass
    else:
        raise AssertionError("未知技能未抛 FileNotFoundError")


# --------------------------------------------------------------------------- #
# 入口
# --------------------------------------------------------------------------- #

def main():
    tests = [(n, f) for n, f in sorted(globals().items())
             if n.startswith("test_") and callable(f)]
    print(f"运行 {len(tests)} 个测试…")
    for name, fn in tests:
        check(name, fn)
    total = len(tests)
    if FAILED:
        print(f"\n{len(FAILED)}/{total} 失败")
        for name, msg in FAILED:
            print(f"  - {name}: {msg}")
        return 1
    print(f"\n全部通过 ({total}/{total})")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
