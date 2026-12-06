"""Shared helpers for agent-office.

Everything here is dependency-light (stdlib only) so every skill can import it
without dragging in heavy third-party packages.
"""
from __future__ import annotations

import datetime as _dt
import json
import math
import re
import unicodedata
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent

def rel_path(path) -> str:
    """Provenance paths inside skill json.

    Stored repo-relative when the file lives under ROOT, so committed skill
    files are portable and do not leak a workstation's absolute path.
    Anything outside the repo keeps its absolute form (still useful provenance).
    """
    p = Path(path)
    try:
        return p.resolve().relative_to(ROOT).as_posix()
    except (ValueError, OSError):
        return str(p)


# --------------------------------------------------------------------------- #
# io
# --------------------------------------------------------------------------- #


def json_load(path, default=None):
    p = Path(path)
    if not p.exists():
        return default
    with p.open("r", encoding="utf-8") as fh:
        return json.load(fh)


def json_dump(path, obj):
    p = Path(path)
    p.parent.mkdir(parents=True, exist_ok=True)
    with p.open("w", encoding="utf-8") as fh:
        json.dump(obj, fh, ensure_ascii=False, indent=2)
    return p


def now_iso():
    return _dt.datetime.now().replace(microsecond=0).isoformat()


def slug(text: str, fallback: str = "skill") -> str:
    """Filesystem-safe id that keeps CJK characters (they are legal on macOS/Linux)."""
    if not text:
        return fallback
    t = unicodedata.normalize("NFKC", str(text)).strip()
    t = re.sub(r"[\\/:*?\"<>|\s]+", "-", t)
    t = re.sub(r"-{2,}", "-", t).strip("-.")
    return t or fallback


# --------------------------------------------------------------------------- #
# colour
# --------------------------------------------------------------------------- #


def hex_to_rgb(value) -> tuple[int, int, int]:
    if isinstance(value, (tuple, list)):
        return tuple(int(v) for v in value[:3])  # type: ignore[return-value]
    s = str(value).strip().lstrip("#")
    if len(s) == 3:
        s = "".join(ch * 2 for ch in s)
    if len(s) > 6:  # RRGGBBAA
        s = s[:6]
    return int(s[0:2], 16), int(s[2:4], 16), int(s[4:6], 16)


def rgb_to_hex(rgb) -> str:
    return "#" + "".join(f"{max(0, min(255, int(round(v)))):02X}" for v in tuple(rgb)[:3])


def mix(c1, c2, t: float) -> str:
    """Linear blend, t=0 → c1, t=1 → c2."""
    a, b = hex_to_rgb(c1), hex_to_rgb(c2)
    return rgb_to_hex(tuple(a[i] + (b[i] - a[i]) * t for i in range(3)))


def shift(color, amount: float) -> str:
    """Negative → darker, positive → lighter."""
    target = "#000000" if amount < 0 else "#FFFFFF"
    return mix(color, target, abs(amount))


def luminance(color) -> float:
    r, g, b = (v / 255.0 for v in hex_to_rgb(color))

    def lin(c):
        return c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4

    return 0.2126 * lin(r) + 0.7152 * lin(g) + 0.0722 * lin(b)


def contrast_ratio(c1, c2) -> float:
    l1, l2 = luminance(c1), luminance(c2)
    hi, lo = max(l1, l2), min(l1, l2)
    return (hi + 0.05) / (lo + 0.05)


def readable_on(bg, light="#FFFFFF", dark="#111111") -> str:
    return light if contrast_ratio(bg, light) >= contrast_ratio(bg, dark) else dark


def is_dark(color) -> bool:
    return luminance(color) < 0.35


def color_distance(c1, c2) -> float:
    a, b = hex_to_rgb(c1), hex_to_rgb(c2)
    return math.sqrt(sum((a[i] - b[i]) ** 2 for i in range(3)))


def dedupe_colors(colors, threshold: float = 26.0, limit: int = 12):
    """Collapse near-identical colours, keeping the most frequent first.

    `colors` may be a list of hex strings or (hex, weight) tuples.
    """
    pairs = []
    for c in colors:
        if isinstance(c, (tuple, list)) and len(c) == 2 and isinstance(c[1], (int, float)):
            pairs.append((c[0], float(c[1])))
        else:
            pairs.append((c, 1.0))
    pairs.sort(key=lambda p: -p[1])
    out = []
    for col, w in pairs:
        hexcol = col if isinstance(col, str) and col.startswith("#") else rgb_to_hex(col)
        hexcol = hexcol.upper()
        merged = False
        for i, (kept, kw) in enumerate(out):
            if color_distance(kept, hexcol) < threshold:
                out[i] = (kept, kw + w)
                merged = True
                break
        if not merged:
            out.append((hexcol, w))
        if len(out) >= limit:
            break
    return out


# --------------------------------------------------------------------------- #
# text analysis (used by the writing skill, and by ppt body fitting)
# --------------------------------------------------------------------------- #

_CJK = r"\u4e00-\u9fff\u3400-\u4dbf"
_CJK_RE = re.compile(f"[{_CJK}]")
_SENT_SPLIT = re.compile(r"(?<=[。！？!?…])\s*|(?<=[.;])\s+(?=[A-Z\u4e00-\u9fff])")


def has_cjk(text: str) -> bool:
    return bool(_CJK_RE.search(text or ""))


def cjk_ratio(text: str) -> float:
    if not text:
        return 0.0
    cjk = len(_CJK_RE.findall(text))
    letters = len(re.findall(r"[A-Za-z]", text))
    total = cjk + letters
    return cjk / total if total else 0.0


def split_sentences(text: str):
    text = re.sub(r"\s+", " ", (text or "").strip())
    if not text:
        return []
    parts = [p.strip() for p in _SENT_SPLIT.split(text) if p and p.strip()]
    return parts or [text]


def char_len(text: str) -> int:
    """Length in 'display units': CJK counts 2, latin 1 — good for typography math."""
    return sum(2 if _CJK_RE.match(ch) else 1 for ch in text or "")


def tokenize_words(text: str):
    """Chinese: character bigrams. English: lowercase word tokens."""
    if has_cjk(text):
        chars = _CJK_RE.findall(text)
        return ["".join(chars[i:i + 2]) for i in range(len(chars) - 1)]
    return re.findall(r"[a-z0-9']+", (text or "").lower())


_STOP_ZH = set("的了和是在有也就不都而及与着或一个我们你们他们这那为以对从到会被把要可能还很更".replace(" ", ""))
_STOP_EN = {
    "the", "a", "an", "and", "or", "of", "to", "in", "is", "are", "was", "were",
    "it", "this", "that", "for", "on", "with", "as", "at", "by", "be", "we", "you",
}


def keywords(text: str, top: int = 12):
    """Cheap frequency-based keyword extraction (no external models)."""
    words = tokenize_words(text)
    freq = {}
    for w in words:
        if len(w) < 2:
            continue
        if has_cjk(w):
            if any(ch in _STOP_ZH for ch in w):
                continue
        elif w in _STOP_EN:
            continue
        freq[w] = freq.get(w, 0) + 1
    ranked = sorted(freq.items(), key=lambda kv: (-kv[1], kv[0]))
    return [w for w, _ in ranked[:top]]


def bigrams_shared(a: str, b: str) -> float:
    """Jaccard similarity over token sets — used for style clustering."""
    sa, sb = set(tokenize_words(a)), set(tokenize_words(b))
    if not sa or not sb:
        return 0.0
    return len(sa & sb) / len(sa | sb)


# --------------------------------------------------------------------------- #
# markdown outline — the universal "text" input for the ppt skill
# --------------------------------------------------------------------------- #

_RE_H1 = re.compile(r"^#\s+(.*)$")
_RE_H2 = re.compile(r"^##\s+(.*)$")
_RE_H3 = re.compile(r"^###\s+(.*)$")
_RE_QUOTE = re.compile(r"^>\s?(.*)$")
_RE_BULLET = re.compile(r"^(?:[-*+•]|\d+[.)])\s+(.*)$")
_RE_KPI = re.compile(r"^[:：]\s*([^:：]+?)\s*[:：]\s*(.+)$")
_RE_TABLE_ROW = re.compile(r"^\|(.+)\|$")


def parse_outline(md_text: str) -> dict:
    """Parse a light markdown outline into a deck model.

    # Title            → deck title (first H1)
    > subtitle         → deck subtitle
    ## Section         → one slide
    ### Subheading     → sub-title inside the current slide
    - item             → bullet
    :label: value      → KPI stat
    | a | b |          → table row (first row = header)
    ::: note           → speaker note (until blank line)
    plain text         → paragraph
    """
    lines = (md_text or "").splitlines()
    deck = {"title": "", "subtitle": "", "sections": [], "meta": {}}
    cur = None

    def new_section(heading=""):
        s = {"heading": heading, "level": 2, "subtitle": "", "blocks": [], "note": ""}
        deck["sections"].append(s)
        return s

    i, n = 0, len(lines)
    while i < n:
        raw = lines[i]
        line = raw.rstrip()
        stripped = line.strip()
        i += 1
        if not stripped:
            continue
        m = _RE_H1.match(stripped)
        if m and not deck["title"]:
            deck["title"] = m.group(1).strip()
            continue
        m = _RE_H2.match(stripped)
        if m:
            cur = new_section(m.group(1).strip())
            continue
        m = _RE_H3.match(stripped)
        if m:
            if cur is None:
                cur = new_section("")
            cur["subtitle"] = m.group(1).strip()
            continue
        if stripped.startswith(":::"):
            if cur is not None:
                body = [stripped[3:].strip()]
                while i < n and lines[i].strip():
                    body.append(lines[i].strip())
                    i += 1
                cur["note"] = "\n".join(x for x in body if x)
            continue
        if cur is None:
            cur = new_section("")
        m = _RE_QUOTE.match(stripped)
        if m:
            if deck["subtitle"] and not cur["blocks"] and not cur["heading"]:
                deck["subtitle"] = (deck["subtitle"] + " " + m.group(1).strip()).strip()
            elif not cur["subtitle"] and not cur["blocks"]:
                cur["subtitle"] = m.group(1).strip()
            else:
                cur["blocks"].append({"type": "quote", "text": m.group(1).strip()})
            if not deck["subtitle"] and not cur["blocks"]:
                deck["subtitle"] = m.group(1).strip()
            continue
        m = _RE_KPI.match(stripped)
        if m:
            cur["blocks"].append({"type": "kpi", "label": m.group(1).strip(), "value": m.group(2).strip()})
            continue
        m = _RE_TABLE_ROW.match(stripped)
        if m:
            cells = [c.strip() for c in m.group(1).split("|")]
            if all(re.fullmatch(r":?-{2,}:?", c or "--") for c in cells):
                continue
            last = cur["blocks"][-1] if cur["blocks"] else None
            if last and last["type"] == "table":
                last["rows"].append(cells)
            else:
                cur["blocks"].append({"type": "table", "rows": [cells]})
            continue
        m = _RE_BULLET.match(stripped)
        if m:
            last = cur["blocks"][-1] if cur["blocks"] else None
            if last and last["type"] == "bullets":
                last["items"].append(m.group(1).strip())
            else:
                cur["blocks"].append({"type": "bullets", "items": [m.group(1).strip()]})
            continue
        last = cur["blocks"][-1] if cur["blocks"] else None
        if last and last["type"] == "para":
            last["text"] += " " + stripped
        else:
            cur["blocks"].append({"type": "para", "text": stripped})

    # drop leading empty section produced by a stray quote
    deck["sections"] = [s for s in deck["sections"] if s["heading"] or s["blocks"] or s["subtitle"]]
    return deck


def outline_from_text(text: str, title: str | None = None, max_bullets: int = 5) -> dict:
    """Fallback: turn a plain prose blurb into a 1-2 slide outline."""
    paras = [p.strip() for p in re.split(r"\n\s*\n|\r\n\r\n", text or "") if p.strip()]
    deck = {"title": title or (paras[0][:28] if paras else "Untitled"), "subtitle": "", "sections": [], "meta": {}}
    if not paras:
        return deck
    deck["subtitle"] = "" if title else ""
    body = " ".join(paras[1:] or paras[:1])
    sents = split_sentences(body)
    for k in range(0, len(sents), max_bullets):
        chunk = sents[k:k + max_bullets]
        if not chunk:
            break
        deck["sections"].append(
            {"heading": f"要点 {k // max_bullets + 1}", "level": 2, "subtitle": "", "note": "",
             "blocks": [{"type": "bullets", "items": chunk}]}
        )
    return deck


# --------------------------------------------------------------------------- #
# skill store
# --------------------------------------------------------------------------- #

SKILL_KINDS = ("excel", "ppt", "writing")


class SkillStore:
    """Tiny file-backed registry: skills_store/<kind>/<slug>.skill.json

    根目录可用 OFFICE_STORE 环境变量覆盖 —— 测试用它隔离，不污染真实技能库。
    """

    def __init__(self, root=None):
        import os
        if root:
            self.root = Path(root)
        else:
            self.root = Path(os.environ.get("OFFICE_STORE") or (ROOT / "skills_store"))

    def path_for(self, kind: str, name: str) -> Path:
        return self.root / kind / f"{slug(name)}.skill.json"

    def save(self, kind: str, name: str, spec: dict) -> Path:
        spec.setdefault("kind", kind)
        spec.setdefault("name", name)
        spec["updated_at"] = now_iso()
        spec.setdefault("created_at", spec["updated_at"])
        return json_dump(self.path_for(kind, name), spec)

    def load(self, kind: str, name: str) -> dict:
        if name and (str(name).endswith(".json") or "/" in str(name)):
            p = Path(name)
            if p.exists():
                return json_load(p)
        p = self.path_for(kind, name)
        if not p.exists():
            raise FileNotFoundError(
                f"No {kind} skill named '{name}' at {p}. "
                f"Learned: {', '.join(self.list(kind)) or '(none)'}"
            )
        return json_load(p)

    def list(self, kind: str):
        d = self.root / kind
        if not d.exists():
            return []
        return sorted(p.name.replace(".skill.json", "") for p in d.glob("*.skill.json"))

    def delete(self, kind: str, name: str) -> bool:
        p = self.path_for(kind, name)
        if p.exists():
            p.unlink()
            return True
        return False
