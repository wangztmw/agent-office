"""写作系统技能：少样本解析风格 → 建样本库 → 按主题重写出同风格文案。

对外只暴露 CONTRACT.md 第 3 节规定的四个函数：learn / generate / critique / demo。
"""
from __future__ import annotations

import json
from collections import Counter
from pathlib import Path

from core.util import SkillStore, json_dump, now_iso, rel_path, slug

from . import analyze as A
from . import generate as G
from . import templates as T

KIND = "writing"
SUPPORTED_EXT = {".md", ".txt", ".markdown"}


# --------------------------------------------------------------------------- #
# 学习
# --------------------------------------------------------------------------- #

def _read(path) -> str:
    p = Path(path)
    if not p.exists():
        raise FileNotFoundError(f"样本文件不存在: {p}")
    if p.suffix.lower() not in SUPPORTED_EXT:
        raise ValueError(f"不支持的样本格式 {p.suffix}（只收 .md / .txt）: {p}")
    text = p.read_text(encoding="utf-8", errors="replace").strip()
    if len(text) < 40:
        raise ValueError(f"样本太短（{len(text)} 字），无法学到风格: {p}")
    return text


def _merge_structure(profiles: list) -> dict:
    """多个样本的结构对齐后取众数角色 + 平均 ratio。"""
    counts = Counter(len(p["structure"]["sections"]) for p in profiles)
    n = counts.most_common(1)[0][0]
    sections = []
    for i in range(n):
        roles, ratios, sents, heads = [], [], [], []
        for p in profiles:
            secs = p["structure"]["sections"]
            if i < len(secs):
                roles.append(secs[i]["role"])
                ratios.append(secs[i]["ratio"])
                sents.append(secs[i]["sentences"])
                heads += secs[i]["sample_headings"]
        role = Counter(roles).most_common(1)[0][0] if roles else "context"
        ratio = round(sum(ratios) / len(ratios), 3) if ratios else round(1.0 / n, 3)
        sections.append({
            "role": role,
            "name": T.ROLE_NAMES.get(role, "段落"),
            "sentences": max(1, round(sum(sents) / len(sents))) if sents else 2,
            "ratio": ratio,
            "sample_headings": list(dict.fromkeys(heads))[:2],
        })
    # ratio 归一
    total = sum(s["ratio"] for s in sections) or 1
    for s in sections:
        s["ratio"] = round(s["ratio"] / total, 3)
    pattern = "标题→" + "→".join(s["name"] for s in sections)
    return {"pattern": pattern, "sections": sections}


def _merge_lexicon(profiles: list) -> dict:
    out = {}
    for key in ("openers", "transitions", "emphasis", "closers", "cta"):
        seen = []
        for p in profiles:
            for w in p["lexicon"].get(key) or []:
                if w not in seen:
                    seen.append(w)
        out[key] = seen[:8]
    return out


def learn(sample_paths, name: str, options: dict | None = None) -> dict:
    """少样本解析：文体类型、结构骨架、语气、句长分布、词库、排版规则 → 存成技能。"""
    options = dict(options or {})
    if not sample_paths:
        raise ValueError("learn 至少需要一个样本文件")
    if isinstance(sample_paths, (str, Path)):
        sample_paths = [sample_paths]
    texts, files = [], []
    for path in sample_paths:
        texts.append(_read(path))
        files.append(str(path))
    profiles = [A.text_profile(t) for t in texts]

    # 文体：options 强制 > 多数投票
    forced = options.get("doc_type") or options.get("type")
    if forced:
        doc_type = forced
        if doc_type not in A.DOC_TYPES:
            raise ValueError(f"未知文体 '{doc_type}'，可选: {'、'.join(A.DOC_TYPES)}")
    else:
        doc_type = Counter(p["doc_type"] for p in profiles).most_common(1)[0][0]

    signatures = A.signature_phrases(texts, min_docs=min(2, max(1, len(texts))), limit=8)

    def avg(key, sub):
        vals = [p[key][sub] for p in profiles if isinstance(p[key].get(sub), (int, float))]
        return round(sum(vals) / len(vals), 3) if vals else 0

    person = Counter(p["tone"]["person"] for p in profiles).most_common(1)[0][0]
    emo_words = []
    for p in profiles:
        for w in p["tone"]["emotional_words"]:
            if w not in emo_words:
                emo_words.append(w)
    fmt_mode = Counter(p["format"]["emoji"] for p in profiles).most_common(1)[0][0]
    heading_style = Counter(p["format"]["heading_style"] for p in profiles).most_common(1)[0][0]
    list_style = Counter(p["format"]["list_style"] for p in profiles).most_common(1)[0][0]

    spec = {
        "kind": "copy-style",
        "name": name,
        "version": 1,
        "doc_type": doc_type,
        "n_samples": len(texts),
        "source": {"files": [rel_path(f) for f in files], "learned_at": now_iso()},
        "samples": [
            {"file": rel_path(f), "chars": p["chars"], "n_sentences": p["n_sentences"],
             "fingerprint": f"{p['doc_type']}/{p['tone']['person']}/f={p['tone']['formality']}/"
                            f"avg={p['sentence']['avg_units']}"}
            for f, p in zip(files, profiles)
        ],
        "structure": _merge_structure(profiles),
        "tone": {
            "person": person,
            "formality": avg("tone", "formality"),
            "energy": avg("tone", "energy"),
            "emotional_words": emo_words[:14],
            "banned_words": [],
            "signature_phrases": signatures,
        },
        "sentence": {
            "avg_units": avg("sentence", "avg_units"),
            "p90_units": int(avg("sentence", "p90_units")),
            "question_rate": avg("sentence", "question_rate"),
            "exclaim_rate": avg("sentence", "exclaim_rate"),
            "first_word_openers": list(dict.fromkeys(
                w for p in profiles for w in p["sentence"]["first_word_openers"]))[:6],
        },
        "lexicon": _merge_lexicon(profiles),
        "format": {
            "heading_style": heading_style,
            "list_style": list_style,
            "emoji": fmt_mode,
            "para_max_sentences": int(max(p["format"]["para_max_sentences"] for p in profiles)),
            "use_bold_lead": any(p["format"]["use_bold_lead"] for p in profiles),
        },
        "few_shot": A.pick_few_shot(profiles, signatures, n=min(3, len(texts) + 1)),
    }
    store = SkillStore()
    store.save(KIND, name, spec)
    # 样本原文单独存（spec 里只放摘要，避免过大）
    json_dump(store.root / KIND / f"{slug(name)}.samples.json",
              {"name": name, "texts": [{"file": rel_path(f), "text": t} for f, t in zip(files, texts)]})
    return spec


def load_samples(name: str) -> list:
    store = SkillStore()
    p = store.root / KIND / f"{slug(name)}.samples.json"
    if not p.exists():
        return []
    return (json.loads(p.read_text(encoding="utf-8")) or {}).get("texts") or []


# --------------------------------------------------------------------------- #
# 生成
# --------------------------------------------------------------------------- #

def generate(spec: dict, topic: str, brief: dict | None = None,
             options: dict | None = None) -> str:
    """按主题 + 风格生成 Markdown 文案（确定性引擎优先，LLM 可选）。"""
    if not isinstance(spec, dict) or not spec:
        raise ValueError("generate 需要一个 spec dict（可先 learn）")
    spec = dict(spec)
    if not spec.get("few_shot"):
        samples = load_samples(spec.get("name") or "")
        if samples:
            texts = [s["text"] for s in samples]
            profs = [A.text_profile(t) for t in texts]
            spec["few_shot"] = A.pick_few_shot(profs, (spec.get("tone") or {}).get("signature_phrases") or [])
    brief = dict(brief or {})
    if not brief.get("title"):
        brief["title"] = topic
    return G.generate(spec, topic, brief, options)


# --------------------------------------------------------------------------- #
# 打分
# --------------------------------------------------------------------------- #

def _close(a, b, span):
    return max(0.0, 1.0 - abs(a - b) / span)


def critique(spec: dict, text: str) -> dict:
    """用同一套分析器算 text 的指纹，与 spec 逐维比对。"""
    if not isinstance(spec, dict) or not spec:
        raise ValueError("critique 需要一个 spec dict")
    if not (text or "").strip():
        raise ValueError("critique 收到的文本为空")
    fp = A.text_profile(text)
    tone = spec.get("tone") or {}
    sent = spec.get("sentence") or {}
    fmt = spec.get("format") or {}
    lex = spec.get("lexicon") or {}
    st = spec.get("structure") or {}
    doc_type = spec.get("doc_type") or "通用"
    issues = []

    # 1) 类型匹配
    got_type = fp["doc_type"]
    if got_type == doc_type:
        type_score = 100.0
    elif {got_type, doc_type} <= {"公众号推文", "行业分析", "产品文案"}:
        type_score = 74.0
        issues.append(f"文体判定为「{got_type}」，与该风格的「{doc_type}」接近但不完全一致")
    elif "通用" in (got_type, doc_type):
        type_score = 55.0
        issues.append(f"文体未成形（判定为「{got_type}」），目标风格是「{doc_type}」")
    else:
        type_score = 40.0
        issues.append(f"文体判定为「{got_type}」，与目标风格「{doc_type}」不符")

    # 2) 结构相似（角色序列 + 小节数）
    exp_roles = [s.get("role") for s in (st.get("sections") or [])]
    got_roles = [s.get("role") for s in fp["structure"]["sections"]]
    if exp_roles:
        n = min(len(exp_roles), len(got_roles))
        same = sum(1 for i in range(n) if exp_roles[i] == got_roles[i])
        role_sim = same / max(len(exp_roles), len(got_roles))
        count_pen = _close(len(got_roles), len(exp_roles), max(3, len(exp_roles)))
        struct_score = 100.0 * (0.65 * role_sim + 0.35 * count_pen)
        if len(got_roles) != len(exp_roles):
            issues.append(f"小节数 {len(got_roles)} 个，该风格通常 {len(exp_roles)} 个")
        if role_sim < 0.6:
            issues.append(f"结构顺序偏离：期望 {'→'.join(exp_roles)}，实际 {'→'.join(got_roles)}")
    else:
        struct_score = 60.0

    # 3) 语气
    t_score = 0.0
    if fp["tone"]["person"] == tone.get("person"):
        t_score += 38
    elif {fp["tone"]["person"], tone.get("person")} <= {"第一人称", "第二人称"}:
        t_score += 24
        issues.append(f"人称是「{fp['tone']['person']}」，该风格更偏「{tone.get('person')}」")
    else:
        issues.append(f"人称是「{fp['tone']['person']}」，该风格以「{tone.get('person')}」为主")
    t_score += 30 * _close(fp["tone"]["formality"], tone.get("formality") or 0.45, 0.55)
    t_score += 16 * _close(fp["tone"]["energy"], tone.get("energy") or 0.5, 0.6)
    sigs = tone.get("signature_phrases") or []
    sig_hit = [s for s in sigs if s in text]
    t_score += 16 * (len(sig_hit) / max(1, min(3, len(sigs)))) if sigs else 8
    t_score = min(100.0, t_score)
    if sigs and not sig_hit:
        issues.append(f"未出现任何 signature phrase（该风格的指纹：{'、'.join(sigs[:3])}）")

    # 4) 句长分布
    avg = sent.get("avg_units") or 32
    s_score = 62 * _close(fp["sentence"]["avg_units"], avg, max(12.0, avg * 0.9))
    s_score += 22 * _close(fp["sentence"]["p90_units"], sent.get("p90_units") or avg * 1.6,
                           max(20.0, (sent.get("p90_units") or avg * 1.6) * 0.9))
    s_score += 16 * _close(fp["sentence"]["question_rate"], sent.get("question_rate") or 0.08, 0.22)
    if fp["sentence"]["avg_units"] > avg * 1.7:
        issues.append(f"平均句长 {fp['sentence']['avg_units']} 显示单位，明显高于该风格的 {avg}")

    # 5) 词库覆盖
    pools = []
    for key in ("transitions", "emphasis", "openers", "closers", "cta"):
        pools += [w for w in (lex.get(key) or []) if len(w) >= 2]
    pools += [w for w in sigs if len(w) >= 2]
    if pools:
        hit = sum(1 for w in set(pools) if w in text)
        cov = hit / len(set(pools))
        l_score = 100.0 * min(1.0, cov / 0.42)
        if cov < 0.12:
            issues.append(f"风格词库命中率只有 {cov:.0%}（{hit}/{len(set(pools))}），用词与该风格差距较大")
    else:
        l_score = 70.0

    # 6) 格式合规
    f_score = 100.0
    want_style = fmt.get("heading_style") or "## {title}"
    if want_style != "none":
        if fp["format"]["heading_style"] == "none":
            f_score -= 30
            issues.append(f"缺少小标题（该风格使用 `{want_style}`）")
        elif not re_fullmatch_style(want_style, fp["format"]["heading_style"]):
            f_score -= 10
    else:
        if fp["format"]["heading_style"] != "none":
            f_score -= 18
            issues.append("该风格不使用小标题，但正文出现了标题层级")
    pmax = int(fmt.get("para_max_sentences") or 3)
    over = [i + 1 for i, n in enumerate(fp["para_sentences"]) if n > pmax]
    if over:
        worst = max(fp["para_sentences"])
        f_score -= min(34, 9 * len(over))
        issues.append(f"第 {over[0]} 段有 {max(fp['para_sentences'][over[0] - 1], 0) or worst} 句话，"
                      f"超过该风格的 {pmax} 句上限（共 {len(over)} 段超标）")
    want_emoji = fmt.get("emoji") or "none"
    if fp["format"]["emoji"] != want_emoji:
        if want_emoji == "none" and fp["format"]["emoji"] != "none":
            f_score -= 14
            issues.append(f"该风格几乎不用 emoji，检测到 {fp['emoji']} 个")
        elif want_emoji == "heavy" and fp["format"]["emoji"] == "none":
            f_score -= 16
            issues.append("该风格 emoji 使用密集，而正文几乎没有 emoji")
        else:
            f_score -= 6
    f_score = max(0.0, min(100.0, f_score))

    dims = {
        "类型匹配": round(type_score, 1),
        "结构相似": round(struct_score, 1),
        "语气一致": round(t_score, 1),
        "句长分布": round(s_score, 1),
        "词库覆盖": round(l_score, 1),
        "格式合规": round(f_score, 1),
    }
    weights = {"类型匹配": 0.18, "结构相似": 0.22, "语气一致": 0.18,
               "句长分布": 0.16, "词库覆盖": 0.14, "格式合规": 0.12}
    total = sum(dims[k] * w for k, w in weights.items())
    return {
        "score": round(total, 1),
        "dims": dims,
        "issues": issues[:8],
        "detected": {"doc_type": got_type, "person": fp["tone"]["person"],
                     "avg_units": fp["sentence"]["avg_units"], "chars": fp["chars"],
                     "sections": [s.get("role") for s in fp["structure"]["sections"]],
                     "signature_hits": sig_hit},
    }


def re_fullmatch_style(want: str, got: str) -> bool:
    """小标题风格是否同类（## 一、 / ## n. / ## 裸标题）。"""
    def kind(s):
        if "一、" in s:
            return "cn"
        if "{n}" in s or s.startswith("## ") and s.split()[1:2] and s.split()[1].rstrip(".").isdigit():
            return "num"
        return "plain"
    return kind(want) == kind(got)


# --------------------------------------------------------------------------- #
# 演示：造样本 → 学两个风格 → 各生成一篇 → 互评打分 → 风格报告
# --------------------------------------------------------------------------- #

def _sample_dir(base) -> Path:
    d = Path(base) / "writing" / "samples"
    d.mkdir(parents=True, exist_ok=True)
    return d


def _write_samples(base) -> dict:
    from . import seed
    d = _sample_dir(base)
    files = {}
    for group, mapping in (("b2b", seed.B2B_SAMPLES), ("xhs", seed.XHS_SAMPLES), ("news", seed.NEWS_SAMPLES)):
        for fname, text in mapping.items():
            p = d / fname
            p.write_text(text.strip() + "\n", encoding="utf-8")
            files[fname] = p
    return files


def _contrast_table(specs: dict) -> str:
    a, b = specs["b2b-saas"], specs["xiaohongshu"]
    rows = [
        ("文体类型", a.get("doc_type"), b.get("doc_type")),
        ("结构骨架", (a.get("structure") or {}).get("pattern"), (b.get("structure") or {}).get("pattern")),
        ("小节数", len((a.get("structure") or {}).get("sections") or []),
         len((b.get("structure") or {}).get("sections") or [])),
        ("人称", a["tone"].get("person"), b["tone"].get("person")),
        ("正式度", a["tone"].get("formality"), b["tone"].get("formality")),
        ("能量", a["tone"].get("energy"), b["tone"].get("energy")),
        ("平均句长(显示单位)", a["sentence"].get("avg_units"), b["sentence"].get("avg_units")),
        ("p90 句长", a["sentence"].get("p90_units"), b["sentence"].get("p90_units")),
        ("疑问句率", a["sentence"].get("question_rate"), b["sentence"].get("question_rate")),
        ("感叹句率", a["sentence"].get("exclaim_rate"), b["sentence"].get("exclaim_rate")),
        ("小标题风格", a["format"].get("heading_style"), b["format"].get("heading_style")),
        ("列表风格", a["format"].get("list_style"), b["format"].get("list_style")),
        ("emoji 强度", a["format"].get("emoji"), b["format"].get("emoji")),
        ("每段最多句数", a["format"].get("para_max_sentences"), b["format"].get("para_max_sentences")),
        ("转折词", "、".join((a["lexicon"].get("transitions") or [])[:5]) or "—",
         "、".join((b["lexicon"].get("transitions") or [])[:5]) or "—"),
        ("强调词", "、".join((a["lexicon"].get("emphasis") or [])[:5]) or "—",
         "、".join((b["lexicon"].get("emphasis") or [])[:5]) or "—"),
        ("结尾 CTA", "、".join((a["lexicon"].get("cta") or [])[:3]) or (a["lexicon"].get("closers") or ["—"])[0],
         "、".join((b["lexicon"].get("cta") or [])[:3]) or (b["lexicon"].get("closers") or ["—"])[0]),
        ("signature phrases", "、".join((a["tone"].get("signature_phrases") or [])[:5]) or "—",
         "、".join((b["tone"].get("signature_phrases") or [])[:5]) or "—"),
        ("情感词", "、".join((a["tone"].get("emotional_words") or [])[:6]) or "—",
         "、".join((b["tone"].get("emotional_words") or [])[:6]) or "—"),
    ]
    lines = ["| 维度 | b2b-saas（公众号推文） | xiaohongshu（小红书种草） |", "| --- | --- | --- |"]
    for k, va, vb in rows:
        lines.append(f"| {k} | {va} | {vb} |")
    return "\n".join(lines)


def demo(dir: str = "examples") -> dict:
    """端到端演示：造 10 篇样本 → 学两个风格 → 各生成一篇 → 交叉打分 → 出风格报告。"""
    base = Path(dir)
    base.mkdir(parents=True, exist_ok=True)
    files = _write_samples(base)
    b2b_paths = [str(files[f]) for f in sorted(files) if f.startswith("0") and f.endswith(".md")]
    xhs_paths = [str(files[f]) for f in sorted(files) if f.startswith("xhs_")]
    news_paths = [str(files[f]) for f in sorted(files) if f.startswith("news_")]
    if not b2b_paths or not xhs_paths:
        raise ValueError("示例样本缺失，无法演示")

    spec_b2b = learn(b2b_paths, "b2b-saas")
    spec_xhs = learn(xhs_paths, "xiaohongshu")
    spec_news = learn(news_paths, "news-release")
    specs = {"b2b-saas": spec_b2b, "xiaohongshu": spec_xhs}

    topic_a = "企业如何把 AI Agent 真正落进日常流程"
    topic_b = "周末露营装备清单"
    out_a = generate(spec_b2b, topic_a, {"word_count": 800,
                                        "audience": "正在做自动化的企业团队",
                                        "points": ["把重复判断交给 Agent，把例外留给人",
                                                   "先接入一个高频、低风险的流程",
                                                   "给 Agent 明确的失败出口"]})
    out_b = generate(spec_xhs, topic_b, {"word_count": 600,
                                        "keywords": ["露营", "新手露营", "户外"],
                                        "points": ["帐篷别贪大", "睡袋不能省", "炉具够用就好",
                                                   "头灯必备", "垃圾袋一定带"]})
    pa = base / "writing" / "out_b2b.md"
    pb = base / "writing" / "out_xhs.md"
    pa.write_text(out_a, encoding="utf-8")
    pb.write_text(out_b, encoding="utf-8")

    # 交叉打分：自己的风格 vs 对方的风格
    s_aa = critique(spec_b2b, out_a)
    s_ab = critique(spec_xhs, out_a)
    s_bb = critique(spec_xhs, out_b)
    s_ba = critique(spec_b2b, out_b)
    # 对照组：随手写的差文案 / 新闻通稿
    from . import seed
    s_bad_b2b = critique(spec_b2b, seed.CASUAL_BAD)
    s_bad_xhs = critique(spec_xhs, seed.CASUAL_BAD)
    news_text = (base / "writing" / "samples" / sorted(files)[0]) if False else None  # noqa: F841
    s_news = critique(spec_b2b, next(iter(seed.NEWS_SAMPLES.values())))

    scores = {
        "b2b稿×b2b风格": s_aa["score"], "b2b稿×小红书风格": s_ab["score"],
        "xhs稿×小红书风格": s_bb["score"], "xhs稿×b2b风格": s_ba["score"],
        "差文案×b2b风格": s_bad_b2b["score"], "差文案×小红书风格": s_bad_xhs["score"],
        "新闻稿×b2b风格": s_news["score"],
    }
    checks = [
        f"generate(b2b) 一致度 {s_aa['score']} > 78 → {s_aa['score'] > 78}",
        f"generate(xhs) 一致度 {s_bb['score']} > 78 → {s_bb['score'] > 78}",
        f"差文案 × b2b 风格 {s_bad_b2b['score']} < 70 → {s_bad_b2b['score'] < 70}",
        f"差文案 × 小红书风格 {s_bad_xhs['score']} < 70 → {s_bad_xhs['score'] < 70}",
        f"交叉验证 b2b稿在小红书风格下 {s_ab['score']} < 本风格 {s_aa['score']} → {s_ab['score'] < s_aa['score'] - 5}",
        f"交叉验证 xhs稿在 b2b 风格下 {s_ba['score']} < 本风格 {s_bb['score']} → {s_ba['score'] < s_bb['score'] - 5}",
        f"新闻稿在 b2b 风格下 {s_news['score']} 明显低于 b2b 自产稿 → {s_news['score'] < s_aa['score']}",
        f"b2b 稿无占位符 → {not any(w in out_a for w in ('此处', 'XXX', '[内容]', '待填'))}",
        f"xhs 稿无占位符 → {not any(w in out_b for w in ('此处', 'XXX', '[内容]', '待填'))}",
        f"b2b 稿正文含主题术语 → {'AI Agent' in out_a}",
    ]

    # 风格报告
    rep = [
        "# 写作技能 · 风格对照报告",
        "",
        f"样本库：`{rel_path(base / 'writing' / 'samples')}`（B2B 公众号 6 篇 / 小红书 3 篇 / 新闻通稿 1 篇）",
        "",
        "## 一、两个技能的风格指纹对照",
        "",
        _contrast_table(specs),
        "",
        "## 二、生成结果与一致度打分",
        "",
        f"- 主题 A（b2b-saas 风格）：**{topic_a}** → `examples/writing/out_b2b.md`（{len(out_a)} 字符）",
        f"- 主题 B（xiaohongshu 风格）：**{topic_b}** → `examples/writing/out_xhs.md`（{len(out_b)} 字符）",
        "",
        "### 交叉评分矩阵（行=文稿，列=评分所用风格）",
        "",
        "| 文稿 | b2b-saas | xiaohongshu |",
        "| --- | --- | --- |",
        f"| out_b2b.md | **{s_aa['score']}** | {s_ab['score']} |",
        f"| out_xhs.md | {s_ba['score']} | **{s_bb['score']}** |",
        f"| 随手写的差文案（对照） | {s_bad_b2b['score']} | {s_bad_xhs['score']} |",
        f"| 新闻通稿样本（异类风格对照） | {s_news['score']} | — |",
        "",
        "对角线应显著高于非对角线 —— 这就是「风格可区分」的量化证据。",
        "",
        "### 分维明细（自产稿 vs 自己的风格）",
        "",
        "| 维度 | out_b2b.md × b2b-saas | out_xhs.md × xiaohongshu |",
        "| --- | --- | --- |",
    ]
    for k in s_aa["dims"]:
        rep.append(f"| {k} | {s_aa['dims'][k]} | {s_bb['dims'][k]} |")
    rep += ["", "### critique 给出的具体问题（自产稿）", ""]
    for tag, sc in (("out_b2b.md", s_aa), ("out_xhs.md", s_bb)):
        rep.append(f"- **{tag}**：" + ("无" if not sc["issues"] else "；".join(sc["issues"])))
    rep += ["", "### critique 对差文案的判定（对照组）", ""]
    rep.append("- 总分 " + str(s_bad_b2b["score"]) + "：" + "；".join(s_bad_b2b["issues"]))
    rep += ["", "## 三、自检结论", ""]
    rep += [f"- {c}" for c in checks]
    rep_path = base / "writing" / "style_report.md"
    rep_path.write_text("\n".join(rep) + "\n", encoding="utf-8")

    artifacts = [str(pa), str(pb), str(rep_path)] + [str(p) for p in sorted(_sample_dir(base).glob("*.md"))]
    return {
        "artifacts": artifacts,
        "checks": checks,
        "scores": scores,
        "skills": {"b2b-saas": spec_b2b["name"], "xiaohongshu": spec_xhs["name"],
                   "news-release": spec_news["name"]},
        "signature_phrases": {
            "b2b-saas": spec_b2b["tone"]["signature_phrases"],
            "xiaohongshu": spec_xhs["tone"]["signature_phrases"],
        },
    }
