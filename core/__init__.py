"""agent-office core package."""
from .util import (  # noqa: F401
    ROOT, SkillStore, SKILL_KINDS, char_len, cjk_ratio, color_distance,
    contrast_ratio, dedupe_colors, has_cjk, hex_to_rgb, is_dark, json_dump,
    json_load, keywords, mix, now_iso, outline_from_text, parse_outline,
    readable_on, rgb_to_hex, shift, slug, split_sentences,
)
