#!/usr/bin/env python3
"""writing skill 测试：learn → spec 关键字段 / generate 可读性 / critique 区分度 / 异常路径。

    python3 tests/test_writing.py
    python3 -m pytest -q tests/test_writing.py
"""
import json
import sys
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

import _bootstrap  # noqa: E402  (隔离技能库)

from core.util import SkillStore  # noqa: E402
from skills.writing import api as W  # noqa: E402
from skills.writing import seed  # noqa: E402

TMP = Path(tempfile.mkdtemp(prefix="writing-test-"))
B2B = []
for _name, _text in seed.B2B_SAMPLES.items():
    _p = TMP / _name
    _p.write_text(_text, encoding="utf-8")
    B2B.append(str(_p))
XHS = []
for _name, _text in seed.XHS_SAMPLES.items():
    _p = TMP / _name
    _p.write_text(_text, encoding="utf-8")
    XHS.append(str(_p))

FAILS = []


def check(cond, label, extra=""):
    if cond:
        print(f"  ✓ {label}")
    else:
        print(f"  ✗ {label}  {extra}")
        FAILS.append(label)


def approx(a, b, tol):
    return abs(float(a) - float(b)) <= tol


print("== 1. learn：spec 关键字段 ==")
spec = W.learn(B2B, "t-b2b", options={"doc_type": "公众号推文"})
check(spec["kind"] == "copy-style", "kind = copy-style")
check(spec["doc_type"] == "公众号推文", "doc_type 被 options 强制指定")
check(spec["n_samples"] == len(B2B), f"n_samples = {len(B2B)}")
check(len(spec["structure"]["sections"]) >= 3, "structure.sections 至少 3 段",
      spec["structure"]["sections"])
check("→" in spec["structure"]["pattern"], "structure.pattern 是 role 序列",
      spec["structure"]["pattern"])
check(abs(sum(s["ratio"] for s in spec["structure"]["sections"]) - 1.0) < 0.05,
      "sections.ratio 归一化到 1", [s["ratio"] for s in spec["structure"]["sections"]])
check(spec["tone"]["person"] in ("第一人称", "第二人称", "第三人称"), "tone.person 已判定")
check(0.0 <= spec["tone"]["formality"] <= 1.0, "tone.formality ∈ [0,1]")
check(len(spec["tone"]["signature_phrases"]) >= 2,
      "signature_phrases 至少 2 条（跨样本重复）", spec["tone"]["signature_phrases"])
check(all(len(p) >= 4 for p in spec["tone"]["signature_phrases"]),
      "signature_phrases 每条 ≥4 字")
check(20 <= spec["sentence"]["avg_units"] <= 120,
      f"avg_units 量级合理 = {spec['sentence']['avg_units']}")
check(spec["sentence"]["p90_units"] >= spec["sentence"]["avg_units"] * 0.8,
      "p90_units ≥ avg_units", (spec["sentence"]["p90_units"], spec["sentence"]["avg_units"]))
check(spec["format"]["heading_style"].startswith("##"), "识别到 ## 小标题风格",
      spec["format"]["heading_style"])
check(spec["format"]["para_max_sentences"] >= 1, "para_max_sentences 已统计")
check(2 <= len(spec["few_shot"]) <= 3, "few_shot 2-3 段", len(spec["few_shot"]))
check(all(len(t) > 40 for t in spec["few_shot"]), "few_shot 都是完整段落")
check(len(spec["lexicon"]["transitions"]) >= 1, "lexicon.transitions 非空")
check(len(spec["lexicon"]["emphasis"]) >= 1, "lexicon.emphasis 非空")

print("\n== 2. 手算校验：avg_units 与 char_len 一致 ==")
demo_text = "这是一句十个字的话。第二句同样十个字。"
from core.util import char_len, split_sentences  # noqa: E402
sents = split_sentences(demo_text)
manual = sum(char_len(s) for s in sents) / len(sents)
# 手算：每句 9 个汉字 → 18 显示单位（CJK 记 2），中文标点记 1
expect = {19, 17}
check(set(char_len(s) for s in sents) <= expect | {v for v in range(16, 20)},
      f"char_len 按 CJK=2 计 [{', '.join(str(char_len(x)) for x in sents)}]", sents)
check(approx(manual, (19 + 17) / 2, 0.01), f"手算 avg = {manual}", manual)
from skills.writing.analyze import text_profile  # noqa: E402
check(approx(text_profile(demo_text)["sentence"]["avg_units"], manual, 0.1),
      "分析器 avg_units 与手算一致")

print("\n== 3. 持久化：spec 落盘 + 样本库单独存 ==")
store = SkillStore()
check(store.path_for("writing", "t-b2b").exists(), "skills_store/writing/t-b2b.skill.json 已生成")
samples_file = store.root / "writing" / "t-b2b.samples.json"
check(samples_file.exists(), "样本原文另存 .samples.json")
saved = json.loads(samples_file.read_text(encoding="utf-8"))
check(len(saved["texts"]) == len(B2B), "samples.json 含全部样本原文")
check(len(json.dumps(spec, ensure_ascii=False)) < 60000,
      "spec 体积可控（<60KB）", len(json.dumps(spec, ensure_ascii=False)))
reload_spec = store.load("writing", "t-b2b")
check(reload_spec["name"] == "t-b2b", "SkillStore().load 能读回")

print("\n== 4. generate：离线可读，无占位符 ==")
topic = "企业如何把 AI Agent 真正落进日常流程"
out = W.generate(reload_spec, topic, {"word_count": 800,
                                      "keywords": ["流程", "例外"],
                                      "points": ["把重复判断交给 Agent", "先接入一个高频流程"]})
check(len(out) > 500, f"正文长度 {len(out)} 字符")
check(out.lstrip().startswith("# "), "以 `# ` 标题开头")
check(out.count("\n## ") >= 3, f"小标题 {out.count(chr(10) + '## ')} 个")
for bad in ("此处", "XXX", "[内容]", "待填", "TODO", "占位", "None"):
    check(bad not in out, f"不含占位符 {bad!r}")
check("AI Agent" in out, "主题术语出现在正文")
check("AI Agent" in out.split("\n")[0], "主题出现在标题")
check(out.count("。") >= 12, "句子数量足够", out.count("。"))
check(len(set(split_sentences(out))) >= len(split_sentences(out)) * 0.9,
      "句式重复率低（去重后 ≥90%）",
      (len(set(split_sentences(out))), len(split_sentences(out))))
check(split_sentences(out)[0] != split_sentences(out)[1], "前两句不重复")

print("\n== 5. generate：换主题仍然通顺（术语随主题变） ==")
out2 = W.generate(reload_spec, "数据治理为什么总做成一场运动", {"word_count": 600})
check("数据治理" in out2, "新主题术语出现在正文")
check("AI Agent" not in out2, "旧主题术语不再残留")
check(len(out2) > 400, f"新主题正文 {len(out2)} 字符")

print("\n== 6. critique：自产稿高分，差文案低分（区分度） ==")
s_good = W.critique(reload_spec, out)
s_bad = W.critique(reload_spec, seed.CASUAL_BAD)
check(s_good["score"] > 78, f"generate 产物 > 78，实得 {s_good['score']}")
check(s_bad["score"] < 70, f"随手写的差文案 < 70，实得 {s_bad['score']}")
check(s_good["score"] - s_bad["score"] > 20, f"区分度 {s_good['score'] - s_bad['score']:.1f} > 20")
check(set(s_good["dims"]) == {"类型匹配", "结构相似", "语气一致", "句长分布", "词库覆盖", "格式合规"},
      "dims 六个维度齐全", list(s_good["dims"]))
check(all(0 <= v <= 100 for v in s_good["dims"].values()), "各维度在 0-100")
check(len(s_bad["issues"]) > 0, "差文案有具体 issues")
check(any("段" in i or "句" in i or "标题" in i or "signature" in i for i in s_bad["issues"]),
      "issues 是中文具体问题", s_bad["issues"][:2])

print("\n== 7. critique：超段落句数会被点名 ==")
long_para = "# 标题\n\n## 一、小节\n\n" + "".join(f"这是第{i}句测试句子长度为标准。" for i in range(8))
s_long = W.critique(reload_spec, long_para)
check(any("超过" in i for i in s_long["issues"]), "报出段落句数超限", s_long["issues"][:3])

print("\n== 8. 两种风格互斥（交叉打分显著低） ==")
xhs_spec = W.learn(XHS, "t-xhs", options={"doc_type": "小红书笔记"})
check(xhs_spec["doc_type"] == "小红书笔记", "小红书样本学成小红书技能")
check(xhs_spec["format"]["emoji"] in ("light", "heavy"), "识别到 emoji 使用",
      xhs_spec["format"]["emoji"])
check(xhs_spec["tone"]["formality"] < spec["tone"]["formality"],
      f"小红书正式度更低 ({xhs_spec['tone']['formality']} < {spec['tone']['formality']})")
out_x = W.generate(xhs_spec, "周末露营装备清单", {"points": ["帐篷别贪大", "睡袋不能省"]})
check("#" in out_x.splitlines()[-1], "小红书产物带 hashtag")
import re as _re
_EMO = _re.compile("[\U0001F300-\U0001FAFF\u2600-\u27BF\u2B00-\u2BFF]")
check(len(_EMO.findall(out_x)) >= 4, f"小红书产物带 emoji（{len(_EMO.findall(out_x))} 个）")
x_own = W.critique(xhs_spec, out_x)["score"]
x_cross = W.critique(xhs_spec, out)["score"]
b_own = W.critique(reload_spec, out)["score"]
b_cross = W.critique(reload_spec, out_x)["score"]
check(x_own > 78, f"xhs 自产稿 {x_own} > 78")
check(x_own - x_cross > 15, f"xhs 稿跨风格降分 {x_own} → {x_cross}")
check(b_own - b_cross > 15, f"b2b 稿跨风格降分 {b_own} → {b_cross}")

print("\n== 9. 异常路径 ==")
for label, fn, exc in (
    ("空样本列表", lambda: W.learn([], "x"), ValueError),
    ("不存在的文件", lambda: W.learn([str(TMP / "nope.md")], "x"), FileNotFoundError),
    ("空主题 generate", lambda: W.generate(reload_spec, "  "), ValueError),
    ("空 spec critique", lambda: W.critique({}, "文本"), ValueError),
    ("空文本 critique", lambda: W.critique(reload_spec, "   "), ValueError),
    ("未知 doc_type", lambda: W.learn(B2B, "x", options={"doc_type": "不存在的文体"}), ValueError),
):
    try:
        fn()
        check(False, f"{label} 应该抛 {exc.__name__}")
    except exc as e:
        check(True, f"{label} → {type(e).__name__}: {str(e)[:40]}")

short = TMP / "short.md"
short.write_text("太短", encoding="utf-8")
try:
    W.learn([str(short)], "x")
    check(False, "过短样本应该抛 ValueError")
except ValueError as e:
    check(True, f"过短样本 → ValueError: {str(e)[:30]}")

bad_ext = TMP / "a.pdf"
bad_ext.write_bytes(b"%PDF-1.4 fake")
try:
    W.learn([str(bad_ext)], "x")
    check(False, "不支持的扩展名应该抛 ValueError")
except ValueError as e:
    check(True, f"不支持的扩展名 → ValueError: {str(e)[:30]}")

# 清理测试过程中写入的技能（保持 skills_store 干净）
for _n in ("t-b2b", "t-xhs"):
    SkillStore().delete("writing", _n)

print("\n" + ("=" * 60))
if FAILS:
    print(f"✗ {len(FAILS)} 项失败: " + "; ".join(FAILS))
    sys.exit(1)
print("✓ all writing tests passed")
