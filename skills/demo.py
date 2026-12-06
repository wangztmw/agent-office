"""端到端演示：三个技能各跑一遍，再做一次跨技能串联（文案 → 大纲 → PPT）。

用法：
    python3 office.py demo            # 全部
    python3 office.py demo --fresh    # 先清空 examples/ 下的产物
"""
from __future__ import annotations

import shutil
import sys
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from core.util import SkillStore  # noqa: E402


def _hr(title):
    print("\n" + "═" * 68)
    print(f"  {title}")
    print("═" * 68)


def _step(label, fn):
    t0 = time.time()
    try:
        out = fn()
        print(f"  ✓ {label}  ({time.time() - t0:.1f}s)")
        return out, None
    except Exception as exc:  # noqa: BLE001
        print(f"  ✗ {label}: {type(exc).__name__}: {exc}")
        return None, exc


def run_all(fresh: bool = False):
    from skills.excel import api as excel_api
    from skills.ppt import api as ppt_api
    from skills.writing import api as writing_api

    if fresh:
        for sub in ("excel", "ppt", "writing", "cross"):
            d = ROOT / "examples" / sub
            if d.exists():
                shutil.rmtree(d)
        store = SkillStore()
        for kind in ("excel", "ppt", "writing"):
            for name in store.list(kind):
                store.delete(kind, name)

    summary = {}
    _hr("1/4  Excel 核算技能：解析 → 学成技能 → 换输入重建 → 多表组合")
    summary["excel"], _ = _step("excel.demo", lambda: excel_api.demo(str(ROOT / "examples")))

    _hr("2/4  相机 PPT 技能：拍下 PPT / 图片 → 学成模板 → 文本渲染成同风格 deck")
    summary["ppt"], _ = _step("ppt.demo", lambda: ppt_api.demo(str(ROOT / "examples")))

    _hr("3/4  写作系统技能：少样本学风格 → 按主题重写 → 一致性打分")
    summary["writing"], _ = _step("writing.demo", lambda: writing_api.demo(str(ROOT / "examples")))

    _hr("4/4  跨技能串联：一篇文案 → 一份 deck")
    cross, _ = _step("copy → outline → deck", lambda: cross_demo(ppt_api))
    summary["cross"] = cross

    _hr("汇总")
    store = SkillStore()
    for kind in ("excel", "ppt", "writing"):
        print(f"  技能库 {kind:8s}: {', '.join(store.list(kind)) or '(空)'}")
    for key, val in summary.items():
        if isinstance(val, dict):
            arts = val.get("artifacts") or []
            print(f"  {key:8s}: 产出 {len(arts)} 个文件" + (f" → {arts[0]}" if arts else ""))
    print("\n  下一步：python3 office.py skill list / 看 examples/ 下的产物")
    return 0 if all(v is not None for v in summary.values()) else 1


def cross_demo(ppt_api):
    """把写作技能生成的公众号文案，直接变成两份不同风格的 deck。"""
    ex = ROOT / "examples"
    src = ex / "writing" / "out_b2b.md"
    artifacts = []
    if not src.exists():
        raise FileNotFoundError(f"缺少写作产物 {src}，请先跑第 3 步")
    text = src.read_text(encoding="utf-8")
    store = SkillStore()
    themes = [t for t in store.list("ppt")]
    outdir = ex / "cross"
    outdir.mkdir(parents=True, exist_ok=True)
    deck = ppt_api.outline(text, title=None)
    for theme in themes:
        spec = store.load("ppt", theme)
        out = outdir / f"copy_as_deck_{theme}.pptx"
        rep = ppt_api.build(spec, deck, str(out))
        print(f"      {theme:18s} → {out.name}  {rep.get('slides')} 页")
        artifacts.append(str(out))
    return {"artifacts": artifacts, "themes": themes}


if __name__ == "__main__":
    raise SystemExit(run_all("--fresh" in sys.argv))
