"""文案风格分析器：一篇文本 → 可量化的风格指纹（dict）。

不做 NLP 模型，全部是启发式统计，但每个维度都有明确的判定依据，
方便 critique 用同一套分析器做双向比对。
"""
from __future__ import annotations

import re
from collections import Counter

from core.util import bigrams_shared, char_len, keywords, split_sentences  # noqa: F401

from . import templates as T

CJK_RE = re.compile(r"[\u4e00-\u9fff]")
LATIN_RE = re.compile(r"[A-Za-z][A-Za-z0-9.+#\-]*")
EMOJI_RE = re.compile("[\U0001F300-\U0001FAFF\u2600-\u27BF\u2B00-\u2BFF\uFE0F\u2728\u2705\u26A0]")
H1_RE = re.compile(r"^#\s+(.*)$")
H2_RE = re.compile(r"^##\s+(.*)$")
H3_RE = re.compile(r"^###\s+(.*)$")
BULLET_RE = re.compile(r"^\s*(?:[-*+•]\s+|\d+[.)]\s+)")
ORDER_HEAD_RE = re.compile(r"^##\s+([一二三四五六七八九十]+)、")

DOC_TYPES = ["公众号推文", "产品文案", "行业分析", "小红书笔记", "新闻稿", "方案", "通用"]

# 角色判定关键词
ROLE_KW = {
    "hook": ["先说结论", "先承认", "先看", "从一个熟悉的场景", "围绕", "最近被讨论",
             "先说一件事", "把这件事摊开", "关于"],
    "pain": ["但是", "却", "难", "痛", "烦", "问题", "瓶颈", "困境", "卡", "返工", "掉", "失败",
             "没人", "变形", "误区", "坑", "最贵", "浪费", "焦虑"],
    "solution": ["我们", "通过", "方案", "功能", "做法", "建议", "方法", "可以", "应该", "需要",
                 "关键", "把", "顺序", "分三类", "怎么做", "路径"],
    "proof": ["%", "数据", "案例", "比如", "举例", "统计", "压到", "缩短", "提高到", "举个例子",
              "举个例子：", "数字", "标准", "九十天"],
    "cta": ["立即", "扫码", "关注", "评论", "联系", "预约", "点击", "告诉我", "私信", "转发",
            "你们团队", "你们"],
    "qa": ["吗", "呢", "？", "?"],
    "close": ["总之", "综上", "一句话", "所以", "最后", "回到", "写在最后", "换一个口径"],
}
NEG_WORDS = {"不是", "不在", "而不是", "不在于"}  # 「不是…而是…」是归因句的标志


# --------------------------------------------------------------------------- #
# markdown 解析
# --------------------------------------------------------------------------- #

def parse_md(text: str) -> dict:
    """切成 [{'heading': str, 'paras': [str]}]，同时抓住标题 / 列表 / 顺序标记。"""
    title = ""
    blocks = []
    cur = {"heading": "", "paras": []}
    buf = []

    def flush():
        nonlocal buf
        if buf:
            para = "".join(buf).strip()
            if para:
                cur["paras"].append(para)
            buf = []

    for raw in (text or "").splitlines():
        line = raw.rstrip()
        if not line.strip():
            flush()
            continue
        m = H1_RE.match(line.strip())
        if m and not title:
            flush()
            title = m.group(1).strip()
            continue
        m = H2_RE.match(line.strip()) or H3_RE.match(line.strip())
        if m:
            flush()
            if cur["heading"] or cur["paras"]:
                blocks.append(cur)
            cur = {"heading": m.group(1).strip(), "paras": []}
            continue
        if BULLET_RE.match(line):
            flush()
            cur["paras"].append(re.sub(BULLET_RE, "", line).strip())
            continue
        buf.append(line.strip())
    flush()
    if cur["heading"] or cur["paras"]:
        blocks.append(cur)
    blocks = [b for b in blocks if b["paras"]]
    # 无小标题的文体（小红书 / 短文案）：按空行段落聚类成若干块，
    # 否则结构只剩一块，学不到「引子→清单→收尾」的骨架
    if len(blocks) == 1 and len(blocks[0]["paras"]) > 4:
        paras = blocks[0]["paras"]
        step = max(2, round(len(paras) / 4))
        blocks = [{"heading": "", "paras": paras[i:i + step]}
                  for i in range(0, len(paras), step)]
    if not blocks:
        blocks = [{"heading": "", "paras": [p.strip() for p in re.split(r"\n\s*\n", text or "") if p.strip()]}]
    return {"title": title, "blocks": blocks}


# --------------------------------------------------------------------------- #
# 逐维统计
# --------------------------------------------------------------------------- #

def _p90(values):
    if not values:
        return 0
    vs = sorted(values)
    return vs[min(len(vs) - 1, int(round(0.9 * (len(vs) - 1))))]


def _person(body: str) -> tuple[str, dict]:
    cnt = {
        "第一人称": len(re.findall(r"我们|咱们|我", body)),
        "第二人称": len(re.findall(r"你们|你|您", body)),
        "第三人称": len(re.findall(r"他们|她们|他|她|其", body)),
    }
    best = max(cnt.items(), key=lambda kv: kv[1])[0] if any(cnt.values()) else "第三人称"
    # 「我们+你们」并重时按读者视角算第二人称
    if cnt["第二人称"] and cnt["第一人称"] and cnt["第二人称"] >= cnt["第一人称"] * 0.6:
        best = "第二人称"
    return best, cnt


def _formality(body: str) -> float:
    sents = max(1, len(split_sentences(body)))
    b = sum(1 for w in T.BUREAU if w in body) / sents
    c = sum(1 for w in T.COLLOQ if w in body) / sents
    score = 0.5 + min(0.35, b * 0.9) - min(0.45, c * 1.1)
    if "您" in body:
        score += 0.05
    return round(max(0.0, min(1.0, score)), 3)


def _energy(body: str, sents, exclaim_rate: float) -> float:
    short = sum(1 for s in sents if char_len(s) <= 24) / max(1, len(sents))
    emo = sum(1 for w in T.EMO_ALL if w in body) / max(1, len(sents))
    e = 0.34 * min(1.0, exclaim_rate * 6) + 0.30 * short + 0.36 * min(1.0, emo * 1.2)
    if EMOJI_RE.search(body):
        e = min(1.0, e + 0.12)
    return round(max(0.0, min(1.0, e)), 3)


def _heading_style(blocks) -> tuple[str, list]:
    heads = [b["heading"] for b in blocks if b["heading"]]
    if not heads:
        return "none", []
    if sum(1 for h in heads if ORDER_HEAD_RE.match("## " + h)) >= max(2, len(heads) // 2):
        return "## 一、{title}", heads
    if sum(1 for h in heads if re.match(r"^\d+[.)、]", h)) >= max(2, len(heads) // 2):
        return "## {n}. {title}", heads
    return "## {title}", heads


def _lexicon(body: str, sentences) -> dict:
    def hits(pool):
        out = []
        for w in pool:
            if w in body:
                out.append(w)
        return out

    # openers：句首 2 字短语（出现 ≥2 次才算风格）
    cnt = Counter(s[:2] for s in sentences if char_len(s) >= 12)
    openers = [w for w, c in cnt.most_common(10) if c >= 2]
    # closers：只保留短、泛化的收尾句（避免把样本里的具体业务句当模板）
    closers = []
    for s in sentences[-3:]:
        s = s.strip().rstrip("。！!，,")
        if 8 <= len(s) <= 22 and not re.search(r"\d", s) and not s.endswith(("？", "?")):
            closers.append(s)
    return {
        "openers": openers[:6],
        "transitions": hits(T.TRANSITIONS),
        "emphasis": hits(T.EMPHASIS),
        "closers": closers[:3],
        "cta": hits(T.CTA_DEFAULT) + hits(["立即", "扫码", "关注", "评论", "预约", "私信", "转发"]),
    }


def _role_of(block: dict, idx: int, total: int, doc_type: str) -> str:
    """给一个分块打角色标签：位置先验 + 关键词命中。"""
    text = block["heading"] + "。" + "".join(block["paras"])
    score = {k: 0.0 for k in ("hook", "context", "pain", "solution", "proof", "qa", "cta", "close")}
    for role, kws in ROLE_KW.items():
        score[role] += sum(1.5 for w in kws if w in text)
    # 痛点词/方案词太容易命中，降权避免「处处是痛点」
    score["pain"] *= 0.75
    score["solution"] *= 0.9
    if any(w in text for w in NEG_WORDS):
        score["pain"] += 1.2
    # 位置先验
    if idx == 0:
        score["hook"] += 6.0          # 位置先验：首块一定是引子
        score["context"] += 1.2
    if idx == total - 1 and total > 1:
        tail = "".join(block["paras"])[-30:]
        if "？" in tail or "?" in tail:
            score["cta"] += 3.0
        score["close"] += 2.6
    if doc_type == "新闻稿":
        score["context"] += 1.4
    if doc_type == "小红书笔记":
        score["hook"] += 1.0 if idx == 0 else 0.0
    role = max(score.items(), key=lambda kv: kv[1])[0]
    return role


def _structure(blocks, doc_type) -> dict:
    total_chars = sum(char_len("".join(b["paras"])) for b in blocks) or 1
    sections = []
    n = len(blocks)
    for i, b in enumerate(blocks):
        role = _role_of(b, i, n, doc_type)
        body = "".join(b["paras"])
        sents = []
        for p in b["paras"]:
            sents += split_sentences(p)
        sections.append({
            "role": role,
            "name": T.ROLE_NAMES.get(role, "段落"),
            "sentences": max(1, round(len(sents) / max(1, len(b["paras"])))),
            "ratio": round(char_len(body) / total_chars, 3),
            "sample_headings": [b["heading"]] if b["heading"] else [],
            "chars": char_len(body),
        })
    # 归并连续同角色，让 pattern 更干净
    pattern = "标题→" + "→".join(s["name"] for s in sections)
    return {"pattern": pattern, "sections": sections}


def text_profile(text: str) -> dict:
    """完整风格指纹。"""
    md = parse_md(text)
    blocks = md["blocks"]
    body = "\n".join("".join(b["paras"]) for b in blocks)
    sents = []
    for b in blocks:
        for p in b["paras"]:
            sents += split_sentences(p)
    sents = [s for s in sents if s.strip()]
    units = [char_len(s) for s in sents]
    n_s = max(1, len(sents))
    q = sum(1 for s in sents if s.rstrip().endswith(("？", "?"))) / n_s
    ex = sum(1 for s in sents if s.rstrip().endswith(("！", "!")) or "！" in s) / n_s
    emoji_n = len(EMOJI_RE.findall(text))
    hashtags = len(re.findall(r"#\S+", text))
    para_sent = [len(split_sentences(p)) for b in blocks for p in b["paras"]] or [1]
    hstyle, heads = _heading_style(blocks)
    person, person_cnt = _person(body)
    # sorted(): T.EMO_ALL is a set, so iteration order varies per process (PYTHONHASHSEED).
    # Sorting first makes most_common()'s tie-breaking deterministic => reproducible skill json.
    emo_hits = [w for w, _ in Counter(sorted(w for w in T.EMO_ALL if w in body)).most_common(12)]

    types = {t: 0.0 for t in DOC_TYPES}
    for b in blocks:
        for p in b["paras"]:
            types["行业分析"] += 0.0
        types["行业分析"] += 0.0
    # 文体打分
    types["小红书笔记"] += min(6.0, emoji_n * 0.9) + min(5.0, hashtags * 1.5)
    types["新闻稿"] += 3.0 * sum(1 for w in ("本报讯", "据介绍", "记者", "据悉", "发布", "表示", "截至目前") if w in text)
    types["方案"] += 1.4 * sum(1 for w in ("方案", "实施", "规划", "阶段", "目录", "预算", "里程碑") if w in text)
    types["方案"] += 0.7 * sum(1 for h in heads if ORDER_HEAD_RE.match("## " + h))
    types["产品文案"] += 1.5 * sum(1 for w in ("点击", "扫码", "立即", "限时", "预约", "免费试用", "下单") if w in text)
    types["行业分析"] += 1.2 * sum(1 for w in ("据", "报告", "数据显示", "趋势", "市场", "行业", "%") if w in text)
    types["行业分析"] += 0.6 * (1 if sum(units) / n_s > 34 else 0)
    types["公众号推文"] += 1.0 * min(4, len(heads))
    types["公众号推文"] += 1.4 * (1 if "你" in body or "您" in body else 0)
    types["公众号推文"] += 1.0 * (1 if 2 <= len(heads) <= 8 else 0)
    types["公众号推文"] += 0.8 * (1 if sum(para_sent) / len(para_sent) <= 3.6 else 0)
    types["公众号推文"] += 0.8 * (1 if not re.search(r"本报讯|记者 林|据介绍", text) else 0)
    types["公众号推文"] += 1.8 * (1 if 3 <= len(heads) <= 8 and len(set(re.findall(r"[^#\n]{6,}", "\n".join(heads)))) >= 2 else 0)
    types["公众号推文"] += 1.0 * (1 if re.search(r"你们|你的|我们", body) else 0)
    types["方案"] -= 1.2 * (1 if re.search(r"你们|你的", body) else 0)
    if emoji_n > 4:
        types["公众号推文"] -= 1.5
    doc_type = max(types.items(), key=lambda kv: kv[1])[0]
    if max(types.values()) < 2.0:
        doc_type = "通用"

    return {
        "doc_type": doc_type,
        "type_scores": {k: round(v, 2) for k, v in types.items()},
        "chars": len(CJK_RE.findall(text)),
        "n_sentences": len(sents),
        "title": md["title"],
        "n_headings": len(heads),
        "headings": heads,
        "n_paras": len(para_sent),
        "para_sentences": para_sent,
        "emoji": emoji_n,
        "hashtags": hashtags,
        "number_mentions": len(re.findall(r"\d+", text)),
        "has_list": bool(re.search(r"(?m)^\s*(?:[-*+•]\s+|\d+[.)]\s+)", text)),
        "structure": _structure(blocks, doc_type),
        "tone": {
            "person": person,
            "person_counts": person_cnt,
            "formality": _formality(body),
            "energy": _energy(body, sents, ex),
            "emotional_words": emo_hits,
        },
        "sentence": {
            "avg_units": round(sum(units) / n_s, 1),
            "p90_units": _p90(units),
            "question_rate": round(q, 3),
            "exclaim_rate": round(ex, 3),
            "first_word_openers": [w for w, c in Counter(s[:2] for s in sents if char_len(s) >= 12).most_common(6)],
        },
        "lexicon": _lexicon(body, sents),
        "format": {
            "heading_style": hstyle,
            "list_style": "1. " if re.search(r"(?m)^\s*\d+[.)]\s+", text) else ("- " if re.search(r"(?m)^\s*[-*+•]\s+", text) else "none"),
            "emoji": "none" if emoji_n <= 2 else ("light" if emoji_n <= 10 else "heavy"),
            "para_max_sentences": max(para_sent),
            "use_bold_lead": "**" in text,
            "has_hashtags": hashtags > 0,
        },
        "sentences": sents,
        "blocks": blocks,
        "body": body,
    }


# --------------------------------------------------------------------------- #
# signature phrases（跨样本重复出现 → 个人风格指纹）
# --------------------------------------------------------------------------- #

_SIG_START_BAD = set("的是在而被他她它我很太有不你咱那这为以对从到会被把要可就还更了着过")
_SIG_END_BAD = set("的是在一了着过和与及而就都也很太有不把被为以对从到会可要")


def signature_phrases(texts, min_docs: int = 2, limit: int = 8) -> list:
    """跨样本重复的 4-8 字中文短语（≥4 字、≥2 篇出现），过滤语法碎片。"""
    per_doc = []
    for t in texts:
        flat = re.sub(r"[^\u4e00-\u9fff]", "", t)
        grams = set()
        for n in (4, 5, 6, 7, 8):
            for i in range(len(flat) - n + 1):
                g = flat[i:i + n]
                if g[0] in _SIG_START_BAD or g[-1] in _SIG_END_BAD:
                    continue
                if re.search(r"[的在了着过]", g[:2] + g[-1:]):
                    continue
                # 语法碎片过滤：「…做了什么」「能被…」「…的话」这类不是风格指纹
                if re.search(r"[什吗呢吧啊]|能被|的话|是不是|有没有", g):
                    continue
                if g[0] in "个些种位次条件条把被":
                    continue
                grams.add(g)
        per_doc.append(grams)
    cnt = Counter()
    for g in per_doc:
        for gram in g:
            cnt[gram] += 1
    cand = [(g, c) for g, c in cnt.items() if c >= min_docs]
    cand.sort(key=lambda kv: (-len(kv[0]), -kv[1], kv[0]))
    kept = []
    for g, c in cand:
        if any(g in k for k in kept):
            continue
        kept.append(g)
        if len(kept) >= limit:
            break
    return kept


def pick_few_shot(profiles: list, signatures: list, n: int = 3) -> list:
    """挑最有代表性的段落：长度接近均值 + 含 signature phrase。"""
    paras = []
    for pf in profiles:
        for b in pf["blocks"]:
            for p in b["paras"]:
                cl = char_len(p)
                if cl < 30:
                    continue
                paras.append((cl, p))
    if not paras:
        return []
    mean = sum(c for c, _ in paras) / len(paras)
    scored = []
    for cl, p in paras:
        s = -abs(cl - mean) / max(1.0, mean)
        if any(sig in p for sig in signatures):
            s += 0.8
        if "不是" in p and "而是" in p:
            s += 0.5
        scored.append((s, p))
    scored.sort(key=lambda x: -x[0])
    out = []
    for _, p in scored:
        if p not in out:
            out.append(p)
        if len(out) >= n:
            break
    return out
