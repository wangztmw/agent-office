"""文案生成引擎：确定性引擎（默认，离线可用）+ 可选 LLM 增强。

确定性引擎的思路：
  1. 按 spec.structure.sections 的 ratio 分配字数预算；
  2. 每个 section 从「句法骨架库」按角色轮转取句，把 slot 填成真实内容
     （主题术语 / brief 要点 / 对比项 / 受众），同一篇内不重复句式；
  3. 用 spec 的 transitions / openers / closers 做衔接，按 para_max_sentences 分段；
  4. 按 heading_style 生成小标题，最后按 format 决定 emoji / 列表 / hashtag。
"""
from __future__ import annotations

import hashlib
import re

from core.util import char_len

from . import templates as T
from .analyze import text_profile  # noqa: F401  (LLM 结果校验用)

LATIN_RE = re.compile(r"[A-Za-z][A-Za-z0-9.+#\-]*")
LATIN_PHRASE_RE = re.compile(r"[A-Za-z][A-Za-z0-9.+#\-]*(?:\s+[A-Za-z][A-Za-z0-9.+#\-]*)*")
CJK_RE = re.compile(r"[\u4e00-\u9fff]")
AUTO_TERM_STOP = {
    "如何", "怎么", "怎样", "为什么", "可以", "我们", "你们", "他们", "真正", "日常", "进行",
    "一个", "这个", "什么", "哪些", "该不该", "到底", "并且", "以及", "还有", "就是", "不是",
}

OPENINGS = [
    "先说结论：{S}做不好的时候，问题通常不在执行，而在没人对结果负责。",
    "先把这个话题摊开：{S}最近被讨论得很热闹，但它真正的难点很少被提起。",
    "如果把{S}当成一个项目，它一定会烂尾；把它当成一种责任，它才开始变好。",
    "关于{S}，大部分讨论都停在工具选型，而真正难的那一步在选型之后。",
    "先说结论：{S}不是一次上线能解决的事，它更像一场关于优先级的持久谈判。",
]


# --------------------------------------------------------------------------- #
# 主题解析：从 topic 里提出「主体 / 次要术语 / 受众」
# --------------------------------------------------------------------------- #

def topic_terms(topic: str, extra=None) -> dict:
    """把主题拆成可以填进句子的术语。

    「企业如何把 AI Agent 真正落进日常流程」→ S=AI Agent, K=日常流程
    「周末露营装备清单」→ S=露营装备清单
    """
    topic = (topic or "").strip()
    latin = [w for w in LATIN_PHRASE_RE.findall(topic) if len(w) > 1]
    zh = LATIN_PHRASE_RE.sub(" ", topic)
    for w in T.TIME_WORDS:
        zh = zh.replace(w, " ")
    chunks = []
    for seg in re.split(r"[，,。；;、\s]+|如何|怎么|怎样|为什么|该不该|把|让|使|真正", zh):
        seg = (seg or "").strip("的了和与及为在")
        seg = re.sub(r"^(?:落进|落地|做好|留住|提升|推动|纳入|接入|打造|实现|跑通|用上|回到|走完)", "", seg)
        if len(seg) < 2 or seg in AUTO_TERM_STOP:
            continue
        chunks.append(seg)
    extra_terms = [t.strip() for t in (extra or []) if t and len(t.strip()) >= 2]
    primary = latin[0] if latin else (extra_terms[0] if extra_terms else (chunks[0] if chunks else topic[:6] or "这件事"))
    if len(primary) > 8 and not LATIN_RE.search(primary):
        primary = primary[:8]
    secondary = ""
    aud_suffix = ("企业", "公司", "团队", "用户", "品牌", "商家")
    for c in chunks:
        if c != primary and len(c) >= 2 and not c.endswith(aud_suffix) \
                and not (c.endswith("流程") and len(chunks) == 1):
            secondary = c if len(c) <= 8 else c[:8]
            break
    if not secondary and extra_terms:
        secondary = extra_terms[0]
    others = [c for c in chunks if c != primary] + extra_terms
    audience = ""
    for c in chunks:
        if c.endswith(("企业", "公司", "团队", "用户", "品牌")):
            audience = c
            break
    seen, uniq = set(), []
    for t in [primary, secondary] + others + latin + extra_terms:
        if t and t not in seen:
            seen.add(t)
            uniq.append(t)
    return {"S": primary, "K": secondary or primary, "terms": uniq,
            "audience": audience or "很多团队", "topic": topic}


# --------------------------------------------------------------------------- #
# 句子工厂
# --------------------------------------------------------------------------- #

class _Maker:
    """按角色取骨架 → 填 slot → 去重，保证一篇里句子不撞车。"""

    def __init__(self, terms: dict, brief: dict, seed: int = 0):
        self.T = terms
        self.brief = brief
        self.seed = seed
        self.used: set[str] = set()
        self.stems: set[str] = set()
        self.i = 0
        self.pair_i = seed % len(T.ASPECT_PAIRS)
        self.points = [p for p in (brief.get("points") or []) if p]
        self.point_i = 0
        self.point_call = 0

    def fill(self, tpl: str) -> str:
        a, b = T.ASPECT_PAIRS[self.pair_i % len(T.ASPECT_PAIRS)]
        d = {
            "{S}": self.T["S"], "{K}": self.T["K"], "{A}": a, "{B}": b,
            "{T}": self.brief.get("audience") or self.T["audience"],
        }
        s = tpl
        for k, v in d.items():
            s = s.replace(k, v)
        return s

    def sentence(self, role: str, prefer_class: str | None = None) -> str:
        classes = [prefer_class] if prefer_class else T.ROLE_CLASSES.get(role, ["judgment"])
        for attempt in range(48):
            cls = classes[(self.i + attempt) % len(classes)]
            pool = T.SKELETONS[cls]
            tpl = pool[(self.seed + self.i * 3 + attempt * 5) % len(pool)]
            s = self.fill(tpl)
            stem = s[:9]
            if s not in self.used and char_len(s) >= 12 and stem not in self.stems:
                self.used.add(s)
                self.stems.add(stem)
                self.i += 1
                if self.i % 2 == 0:
                    self.pair_i += 1
                return s
        s = f"{self.T['S']}这件事，值得再往下看一层。"
        if s in self.used:
            s = f"{self.T['S']}的问题，通常出现在没人负责的那一段。"
        self.used.add(s)
        self.i += 1
        return s

    def point_sentence(self, role: str = "solution") -> str:
        """把 brief.points 里的一个要点写成一句可读的话。"""
        if not self.points or self.point_i >= len(self.points) * 2:
            return self.sentence(role)
        p = self.points[self.point_i % len(self.points)].strip().rstrip("。；;")
        self.point_i += 1
        self.point_call += 1
        forms = [
            f"具体到执行上，「{p}」这一步通常最容易被跳过。",
            f"先把「{p}」做实，比再上一套工具更有用。",
            f"以「{p}」为例，决定结果的不是力度，而是它有没有变成默认动作。",
            f"更关键的是把「{p}」写进流程，让它不依赖某个人的记性。",
            f"回头看，「{p}」恰恰是最容易被当成小事的那一步。",
        ]
        # 从上次用过的下一个句式开始轮转，避免三段都用同一个句式
        for k in range(len(forms)):
            f = forms[(self.point_call + k) % len(forms)]
            if f not in self.used:
                self.used.add(f)
                return f
        return self.sentence(role)


# --------------------------------------------------------------------------- #
# 标题 / 小标题
# --------------------------------------------------------------------------- #

CN_NUMS = "一二三四五六七八九十"


def _apply_heading_style(style: str, title: str, idx: int) -> str:
    """把 spec 归纳出的小标题风格套到 title 上。"""
    if not style or style == "none":
        return ""
    if "一、" in style:
        return f"## {CN_NUMS[idx % 10]}、{title}"
    if "{n}" in style:
        return f"## {idx + 1}. {title}"
    return f"## {title}"


def _heading_for(role: str, maker: "_Maker", idx: int) -> str:
    pool = T.HEADINGS.get(role) or T.HEADINGS["close"]
    return maker.fill(pool[idx % len(pool)])


# --------------------------------------------------------------------------- #
# 通用工具
# --------------------------------------------------------------------------- #

def _default_sections(spec: dict) -> list:
    secs = ((spec.get("structure") or {}).get("sections") or [])
    if secs:
        return secs
    return [
        {"role": "hook", "name": "引子", "ratio": 0.18},
        {"role": "pain", "name": "痛点", "ratio": 0.3},
        {"role": "solution", "name": "方案", "ratio": 0.3},
        {"role": "cta", "name": "行动", "ratio": 0.22},
    ]


def _make_paragraphs(sents: list, max_sent: int) -> list:
    """按真实标点切句后再分组，保证每段句数不超过 spec 上限。"""
    max_sent = max(1, int(max_sent or 3))
    flat = []
    for s in sents:
        flat.extend([x for x in re.split(r"(?<=[。！？])", s) if x.strip()])
    flat = flat or sents
    return ["".join(flat[i:i + max_sent]) for i in range(0, len(flat), max_sent)]


def _join_sentences(sents: list, transitions: list, seed: int) -> list:
    """每隔两句加一个转折词做衔接（只改语流，不改句意）。"""
    if not transitions:
        return sents
    out = []
    for i, s in enumerate(sents):
        heavy = ("更麻烦的是", "更重要的是", "关键在于", "说到底")
        if i and i % 3 == 2 and not s.startswith(tuple(T.TRANSITIONS)) and not any(h in s for h in heavy):
            tr = transitions[(seed + i) % len(transitions)]
            if tr.endswith(("说", "看")):          # 「换句话说」「进一步看」
                s = tr + "，" + s
            elif not s.startswith(("如果", "先", "别", "把", "回到", "你的", "你们")):
                s = tr + "，" + s
        out.append(s)
    return out


def _cjk_len(text: str) -> int:
    return len(CJK_RE.findall(text))


def _as_question(s: str) -> str:
    s = s.strip().rstrip("。！!，,")
    return s + ("？" if not s.endswith(("？", "?")) else "")


# --------------------------------------------------------------------------- #
# 确定性引擎
# --------------------------------------------------------------------------- #

def deterministic(spec: dict, topic: str, brief: dict | None = None) -> str:
    brief = dict(brief or {})
    word_count = int(brief.get("word_count") or 800)
    fmt = spec.get("format") or {}
    lex = spec.get("lexicon") or {}
    doc_type = spec.get("doc_type") or "通用"
    seed = int(hashlib.md5(f"{topic}|{spec.get('name')}".encode()).hexdigest()[:6], 16)
    terms = topic_terms(topic, list(brief.get("keywords") or []))
    maker = _Maker(terms, {"audience": brief.get("audience") or terms["audience"],
                           "points": brief.get("points") or []}, seed)
    S, K = terms["S"], terms["K"]

    if doc_type == "小红书笔记" or fmt.get("emoji") == "heavy":
        return _xhs(spec, topic, brief, terms, word_count, seed)

    title = (brief.get("title") or topic).strip().rstrip("。")
    secs = _default_sections(spec)
    max_sent = int(fmt.get("para_max_sentences") or 3)
    style = fmt.get("heading_style") or "## {title}"
    transitions = lex.get("transitions") or []
    closers = lex.get("closers") or T.CLOSERS
    ctas = ([brief["cta"]] if brief.get("cta") else []) + (lex.get("cta") or T.CTA_DEFAULT)

    parts = [f"# {title}"]
    opening = [
        maker.fill(OPENINGS[seed % len(OPENINGS)]),
        f"围绕{S}的讨论已经很多，但落到{K}这一层，能真正跑起来的动作依然很少。",
        f"我们看过不少团队在这件事上反复起步，卡住的地方高度相似：不是不会做，而是没人为结果负责。",
    ]

    for i, sec in enumerate(secs):
        role = sec.get("role") or "context"
        last = i == len(secs) - 1
        is_close = role in ("cta", "close") or (last and role in ("qa", "cta", "close"))
        budget = max(60, int((sec.get("ratio") or 0.2) * word_count))
        body: list[str] = []

        if i == 0:
            body.extend(opening)
        if is_close:
            if role == "qa":
                body.append(maker.sentence("qa", "question"))
            body.append(maker.sentence("close", "close"))
            body.append(T.CLOSERS[(seed + 1) % len(T.CLOSERS)])
            body.append(_as_question(ctas[seed % len(ctas)]))
        else:
            used, guard = sum(_cjk_len(s) for s in body), 0
            n_sent = max(2, min(7, round(budget / 30)))
            while used < budget and len(body) < n_sent and guard < 14:
                guard += 1
                if role in ("solution", "proof") and maker.points and len(body) % 2 == 1:
                    s = maker.point_sentence(role)
                else:
                    s = maker.sentence(role)
                body.append(s)
                used += _cjk_len(s)
            # 每个小标题下 first 句带一次主题术语，确保「术语真的出现在正文」
            if S not in body[0] and i > 0 and len(terms["terms"]) > 1:
                body[0] = f"回到{S}和{K}的关系上，" + body[0]

        body = _join_sentences(body, transitions, seed + i)
        parts.append("")
        head = _apply_heading_style(style, _heading_for(role, maker, i), i)
        if head:
            parts.append(head)
            parts.append("")
        for para in _make_paragraphs(body, max_sent):
            parts.append(para)
            parts.append("")

    text = "\n".join(parts).strip() + "\n"
    text = re.sub(r"\n{3,}", "\n\n", text)
    if fmt.get("emoji") == "light":
        text = _sprinkle_emoji(text)
    return text


def _sprinkle_emoji(text: str) -> str:
    """light 档：只在 H1 末尾加一个 emoji。"""
    lines = text.split("\n")
    for i, ln in enumerate(lines):
        if ln.startswith("# "):
            lines[i] = ln + " ✍️"
            break
    return "\n".join(lines)


# --------------------------------------------------------------------------- #
# 小红书风（列表 + emoji + hashtag）
# --------------------------------------------------------------------------- #

def _xhs(spec, topic, brief, terms, word_count, seed) -> str:
    """小红书种草风：emoji 小标题 + 清单 + 「三条真心话」+ hashtag。"""
    S = terms["S"]
    emo = T.XHS_EMOJI
    raw_points = [p for p in (brief.get("points") or []) if p] or [c for c in terms["terms"][1:6]]
    points = []
    for p in raw_points:
        p = re.sub(r"^(?:要|先|一定|记得)", "", p.strip().rstrip("。；;，"))
        points.append(p)
    tags = list(brief.get("keywords") or [])[:4] + [S] + [c for c in terms["terms"][1:3]]
    tags = [t.replace("#", "").strip() for t in tags if t and len(t) >= 2]
    seen, uniq = set(), []
    for t in tags:
        if t not in seen:
            seen.add(t)
            uniq.append(t)

    out = [f"# {topic} {emo[seed % len(emo)]}", ""]
    out.append(T.XHS_SKELETONS["hook"][seed % len(T.XHS_SKELETONS["hook"])].replace("{S}", S))
    out.append("")
    lead = [
        f"摸了大半个月门道，把真正值得买的都挑出来了：{S}其实只有几件是刚需",
        f"准备了大半个月才摸出门道，把{S}里真正离不开关的几件整理出来，照这个买真的不踩雷👍",
        f"踩过的坑比用过的还多😭 这篇{S}清单是我认为最省钱的版本，新手直接照抄。",
        f"{S}这件事真的不用一步到位，先用一段时间再升级，钱包会感谢你的🤍",
    ]
    out.append(lead[seed % len(lead)])
    out.append("")
    for i, p in enumerate(points):
        tmpl = T.XHS_SKELETONS["list"][(seed + i) % len(T.XHS_SKELETONS["list"])]
        out.append(emo[(seed + i) % len(emo)] + " " + tmpl.replace("{A}", p))
        out.append("")
    sig = (spec.get("tone") or {}).get("signature_phrases") or []
    tail_name = "血泪教训" if any("血泪" in x for x in sig) else "真心话"
    out.append(f"⚠️ 三条{tail_name}：")
    out.append("")
    adv = T.XHS_SKELETONS["advice"]
    for i in range(3):
        out.append(f"{i + 1}. " + adv[(seed + i) % len(adv)])
    out.append("")
    out.append(T.XHS_SKELETONS["close"][seed % len(T.XHS_SKELETONS["close"])])
    out.append("")
    lex = spec.get("lexicon") or {}
    sampled = [c for c in (lex.get("closers") or []) if c.endswith(("？", "?", "～", "️"))]
    cta = sampled[seed % len(sampled)] if sampled else \
        T.XHS_SKELETONS["cta"][seed % len(T.XHS_SKELETONS["cta"])].replace("{S}", S)
    if "你们" not in cta:
        cta = f"你们{S}踩过什么坑？" + cta
    out.append(cta)
    out.append("")
    out.append(" ".join("#" + t for t in uniq[:6]))
    return "\n".join(out).strip() + "\n"


# --------------------------------------------------------------------------- #
# LLM 增强
# --------------------------------------------------------------------------- #

def _llm_system_prompt(spec: dict) -> str:
    tone = spec.get("tone") or {}
    sent = spec.get("sentence") or {}
    fmt = spec.get("format") or {}
    st = spec.get("structure") or {}
    lex = spec.get("lexicon") or {}
    few = spec.get("few_shot") or []
    body = (
        "你是一位中文商业写作编辑，请严格模仿下面的风格为指定主题写一篇 Markdown 文案。\n"
        f"文体：{spec.get('doc_type')}\n"
        f"结构骨架：{st.get('pattern')}（共 {len(st.get('sections') or [])} 个小节，按此顺序写）\n"
        f"人称：{tone.get('person')}；正式度 {tone.get('formality')}（0 口语 - 1 书面）；能量 {tone.get('energy')}\n"
        f"句长：平均 {sent.get('avg_units')} 显示单位，问句率 {sent.get('question_rate')}\n"
        f"常用转折：{'、'.join(lex.get('transitions') or [])}\n"
        f"强调词：{'、'.join(lex.get('emphasis') or [])}\n"
        f"标志性短语：{'、'.join(tone.get('signature_phrases') or [])}\n"
        f"排版：小标题 `{fmt.get('heading_style')}`；每段最多 {fmt.get('para_max_sentences')} 句；"
        f"emoji {fmt.get('emoji')}\n"
    )
    if few:
        body += "\n风格样例（延续语气，不要照抄内容）：\n" + "\n---\n".join(few[:3]) + "\n"
    body += "\n要求：直接输出 Markdown 正文，不要任何解释、不要出现「以下是」。"
    return body


def llm_write(spec: dict, topic: str, brief: dict | None = None) -> str | None:
    try:
        from core import llm
    except Exception:  # noqa: BLE001
        return None
    if not llm.available():
        return None
    brief = brief or {}
    user = f"主题：{topic}\n"
    if brief.get("audience"):
        user += f"受众：{brief['audience']}\n"
    if brief.get("points"):
        user += "必须覆盖的要点：\n" + "\n".join(f"- {p}" for p in brief["points"]) + "\n"
    user += f"篇幅：约 {brief.get('word_count') or 800} 字\n"
    if brief.get("cta"):
        user += f"结尾行动号召：{brief['cta']}\n"
    out = llm.chat(_llm_system_prompt(spec), user, temperature=0.7, max_tokens=2600)
    if not out or len(out) < 120:
        return None
    return postprocess(out, spec, topic)


def postprocess(text: str, spec: dict, topic: str = "") -> str:
    """去掉「以下是」开场，统一标题层级。"""
    lines = [ln.rstrip() for ln in text.strip().splitlines()]
    while lines and re.match(r"^(以下是|下面是|好的|这是|当然|根据)", lines[0].strip()):
        lines.pop(0)
    while lines and not lines[0].strip():
        lines.pop(0)
    out = []
    for ln in lines:
        if re.match(r"^#{4,}\s", ln):
            ln = "### " + ln.lstrip("# ").strip()
        out.append(ln)
    text = "\n".join(out)
    if not text.lstrip().startswith("# "):
        text = f"# {topic or '正文'}\n\n" + text
    return text.strip() + "\n"


# --------------------------------------------------------------------------- #
# 对外入口
# --------------------------------------------------------------------------- #

def generate(spec: dict, topic: str, brief: dict | None = None, options: dict | None = None) -> str:
    options = options or {}
    brief = dict(brief or {})
    if brief.get("notes"):
        extra = [ln.strip(" -·*#\t") for ln in str(brief["notes"]).splitlines() if 4 <= len(ln.strip()) <= 30]
        if extra:
            brief.setdefault("points", []).extend(extra[:6])
    topic = (topic or "").strip()
    if not topic:
        raise ValueError("generate 需要非空的 topic")
    if options.get("engine") != "offline":
        got = llm_write(spec, topic, brief)
        if got:
            if text_profile(got)["chars"] >= 200:
                return got
    text = deterministic(spec, topic, brief)
    for bad in ("此处", "XXX", "[内容]", "待填", "TODO", "占位符"):
        text = text.replace(bad, "这一步")
    return text
