#!/usr/bin/env python3
"""agent-office — 办公自动化 Agent 技能引擎 CLI。

  python3 office.py skill list
  python3 office.py excel learn examples/sales.xlsx --name sales
  python3 office.py excel build --skill sales --in unit_price=12 -o out.xlsx
  python3 office.py ppt learn examples/deck.pptx --name dark-green
  python3 office.py ppt build --theme dark-green --outline brief.md -o deck.pptx
  python3 office.py write learn samples/*.md --name brand
  python3 office.py write gen --style brand --topic "..." -o copy.md
  python3 office.py demo

契约见 CONTRACT.md。
"""
from __future__ import annotations

import argparse
import json
import sys
import traceback
from pathlib import Path

ROOT = Path(__file__).resolve().parent
sys.path.insert(0, str(ROOT))

from core.util import SkillStore, SKILL_KINDS  # noqa: E402


# --------------------------------------------------------------------------- #
# helpers
# --------------------------------------------------------------------------- #

def die(msg: str, code: int = 2):
    print(f"✗ {msg}", file=sys.stderr)
    raise SystemExit(code)


def kv_pairs(items, flag="--in"):
    """['a=1', 'b=x'] → {'a': '1', 'b': 'x'}, with numeric/boolean coercion."""
    out = {}
    for raw in items or []:
        if "=" not in raw:
            die(f"{flag} 需要 key=value 形式，收到: {raw}")
        k, v = raw.split("=", 1)
        out[k.strip()] = coerce(v.strip())
    return out


def coerce(v: str):
    if v.lower() in ("true", "false"):
        return v.lower() == "true"
    if v == "":
        return ""
    try:
        if any(ch in v for ch in ".eE") and v.replace(".", "", 1).lstrip("-+").isdigit():
            return float(v)
        return int(v)
    except ValueError:
        return v


def load_json_arg(path: str | None):
    if not path:
        return None
    p = Path(path)
    if not p.exists():
        die(f"文件不存在: {path}")
    return json.loads(p.read_text(encoding="utf-8"))


def emit(obj):
    print(json.dumps(obj, ensure_ascii=False, indent=2, default=str))


def _api(kind: str):
    """Lazy import so a broken skill can't take down the rest of the CLI."""
    try:
        if kind == "excel":
            from skills.excel import api as m
        elif kind == "ppt":
            from skills.ppt import api as m
        elif kind == "writing":
            from skills.writing import api as m
        else:
            die(f"未知 skill kind: {kind}")
        return m
    except ImportError as exc:
        die(f"{kind} skill 尚未实现: {exc}", 1)


# --------------------------------------------------------------------------- #
# command handlers
# --------------------------------------------------------------------------- #

def cmd_skill_list(args):
    store = SkillStore()
    result = {}
    for kind in (SKILL_KINDS if not args.kind else [args.kind]):
        result[kind] = store.list(kind)
    if not args.json:
        for kind, names in result.items():
            print(f"{kind:8s} {len(names)} 个" + (": " + ", ".join(names) if names else " (空)"))
        return
    emit(result)


def cmd_excel_learn(args):
    api = _api("excel")
    spec = api.learn(args.file, args.name, sheet=args.sheet,
                     options={"header_row": args.header_row} if args.header_row else None)
    summary = {
        "skill": spec.get("name"), "sheet": spec.get("source", {}).get("sheet"),
        "inputs": [{"key": i["key"], "label": i.get("label"), "cell": i.get("cell"),
                    "default": i.get("default")} for i in spec.get("inputs", [])],
        "outputs": [{"key": o["key"], "label": o.get("label"), "cell": o.get("cell")}
                    for o in spec.get("outputs", [])],
        "formulas": len(spec.get("formulas", [])),
        "cells": len(spec.get("cells", [])),
    }
    if args.json:
        emit(summary)
    else:
        print(f"✓ 学到 excel 技能: {spec['name']}  (sheet={summary['sheet']})")
        print(f"  输入 {len(summary['inputs'])} 个: " +
              ", ".join(f"{i['label'] or i['key']}[{i['key']}]" for i in summary["inputs"]))
        if summary["outputs"]:
            print(f"  输出 {len(summary['outputs'])} 个: " +
                  ", ".join(f"{o['label'] or o['key']}[{o['key']}]" for o in summary["outputs"]))
        print(f"  公式 {summary['formulas']} 条 / 单元格 {summary['cells']} 个")


def _excel_inputs(args):
    inputs = kv_pairs(args.inputs, "--in")
    params = kv_pairs(args.params, "--param")
    if args.inputs_file:
        data = load_json_arg(args.inputs_file) or {}
        for k, v in (data.get("inputs") or {}).items():
            inputs.setdefault(k, v)
        for k, v in (data.get("params") or {}).items():
            params.setdefault(k, v)
        for k, v in (data.get("values") or {}).items():
            inputs.setdefault(k, v)
    return inputs, params


def cmd_excel_eval(args):
    api = _api("excel")
    store = SkillStore()
    spec = store.load("excel", args.skill)
    inputs, params = _excel_inputs(args)
    spec = _with_params(spec, params)
    result = api.evaluate(spec, inputs)
    emit(result)


def _with_params(spec, params):
    if not params:
        return spec
    spec = json.loads(json.dumps(spec))
    for k, v in params.items():
        bucket = spec.setdefault("params", {})
        if k in bucket and isinstance(bucket[k], dict):
            bucket[k]["value"] = v
        else:
            bucket[k] = {"value": v}
    return spec


def cmd_excel_build(args):
    api = _api("excel")
    store = SkillStore()
    spec = _with_params(store.load("excel", args.skill), kv_pairs(args.params, "--param"))
    inputs = kv_pairs(args.inputs, "--in")
    if args.inputs_file:
        data = load_json_arg(args.inputs_file) or {}
        for k, v in (data.get("inputs") or data.get("values") or {}).items():
            inputs.setdefault(k, v)
    report = api.build(spec, inputs, args.out)
    if args.json:
        emit(report)
    else:
        print(f"✓ 生成 {args.out}")
        outs = report.get("outputs") or {}
        for k, v in outs.items():
            print(f"  {k} = {v}")
        for w in report.get("warnings") or []:
            print(f"  ! {w}", file=sys.stderr)


def cmd_excel_compose(args):
    api = _api("excel")
    store = SkillStore()
    names = [n.strip() for n in args.skills.split(",") if n.strip()]
    specs = [store.load("excel", n) for n in names]
    mapping = {"links": []}
    if args.map:
        for chunk in args.map.split(","):
            chunk = chunk.strip()
            if not chunk:
                continue
            if "->" not in chunk:
                die(f"--map 需要 from->to，收到: {chunk}")
            a, b = (x.strip() for x in chunk.split("->", 1))
            if "." not in a or "." not in b:
                die(f"--map 需要 skill.key 形式，收到: {chunk}")
            fa, fk = a.rsplit(".", 1)
            tb, tk = b.rsplit(".", 1)
            mapping["links"].append({"from": f"{fa}.{fk}", "to": f"{tb}.{tk}"})
    pipeline_inputs = kv_pairs(args.inputs, "--in")
    report = api.compose(specs, mapping, args.out, pipeline_inputs=pipeline_inputs)
    if args.json:
        emit(report)
    else:
        print(f"✓ 生成组合工作簿 {args.out}")
        for sheet in report.get("sheets", []):
            print(f"  [{sheet['name']}] " + ", ".join(f"{k}={v}" for k, v in (sheet.get("outputs") or {}).items()))
        for w in report.get("warnings") or []:
            print(f"  ! {w}", file=sys.stderr)


def cmd_ppt_learn(args):
    api = _api("ppt")
    spec = api.learn(args.file, args.name)
    if args.json:
        emit({k: v for k, v in spec.items() if k != "layouts"} | {"layouts": [l["role"] for l in spec.get("layouts", [])]})
    else:
        roles = ", ".join(l["role"] for l in spec.get("layouts", []))
        print(f"✓ 学到 PPT 风格: {spec['name']}  ({spec.get('source', {}).get('type', '?')})")
        print(f"  配色: " + " ".join(spec["palette"][k] for k in ("bg", "fg", "accent", "accent2") if k in spec["palette"]))
        print(f"  版式: {roles}")


def cmd_ppt_build(args):
    api = _api("ppt")
    store = SkillStore()
    spec = store.load("ppt", args.theme)
    text = Path(args.outline).read_text(encoding="utf-8") if args.outline else ""
    report = api.build(spec, text, args.out, options={"title": args.title} if args.title else None)
    if args.json:
        emit(report)
    else:
        print(f"✓ 生成 {args.out}  ({report.get('slides')} 页)")
        for w in report.get("warnings") or []:
            print(f"  ! {w}", file=sys.stderr)


def cmd_write_learn(args):
    api = _api("writing")
    spec = api.learn(args.samples, args.name, options={"doc_type": args.type} if args.type else None)
    if args.json:
        emit({k: v for k, v in spec.items() if k != "samples"})
    else:
        st = spec.get("structure", {})
        print(f"✓ 学到写作风格: {spec['name']}  类型={spec.get('doc_type')}  样本={spec.get('n_samples')}")
        print(f"  结构: {st.get('pattern')}")
        print(f"  语气: 人称={spec['tone'].get('person')} 正式度={spec['tone'].get('formality')}")
        print(f"  句长: 均值={spec['sentence'].get('avg_units')} p90={spec['sentence'].get('p90_units')}")


def cmd_write_gen(args):
    api = _api("writing")
    store = SkillStore()
    spec = store.load("writing", args.style)
    brief = {}
    if args.brief:
        p = Path(args.brief)
        if p.suffix == ".json":
            brief = json.loads(p.read_text(encoding="utf-8"))
        else:
            brief = {"notes": p.read_text(encoding="utf-8")}
    if args.keywords:
        brief["keywords"] = [k.strip() for k in args.keywords.split(",") if k.strip()]
    if args.words:
        brief["word_count"] = args.words
    if args.audience:
        brief["audience"] = args.audience
    if args.points:
        brief["points"] = [p.strip() for p in args.points.split("|") if p.strip()]
    text = api.generate(spec, args.topic, brief or None)
    out = Path(args.out)
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(text, encoding="utf-8")
    score = api.critique(spec, text)
    print(f"✓ 生成 {out}  ({len(text)} 字, 风格一致度 {score.get('score')})")
    if args.print:
        print("\n" + text)
    for issue in (score.get("issues") or [])[:5]:
        print(f"  · {issue}", file=sys.stderr)


def cmd_write_score(args):
    api = _api("writing")
    store = SkillStore()
    spec = store.load("writing", args.style)
    text = Path(args.file).read_text(encoding="utf-8")
    emit(api.critique(spec, text))


def cmd_demo(args):
    from skills.demo import run_all
    run_all(fresh=args.fresh)


# --------------------------------------------------------------------------- #
# parser
# --------------------------------------------------------------------------- #

def build_parser():
    p = argparse.ArgumentParser(
        prog="office", description="agent-office 办公自动化技能引擎",
        formatter_class=argparse.RawDescriptionHelpFormatter, epilog=__doc__)
    sub = p.add_subparsers(dest="cmd", required=True)

    sp = sub.add_parser("skill", help="技能库管理")
    sp.add_argument("action", choices=["list", "path"])
    sp.add_argument("--kind", choices=list(SKILL_KINDS))
    sp.add_argument("--json", action="store_true")
    sp.set_defaults(func=cmd_skill_list)

    # excel
    ex = sub.add_parser("excel", help="Excel 核算技能").add_subparsers(dest="sub", required=True)
    s = ex.add_parser("learn", help="解析 xlsx，学成技能")
    s.add_argument("file"); s.add_argument("--name", required=True)
    s.add_argument("--sheet"); s.add_argument("--header-row", type=int, dest="header_row")
    s.add_argument("--json", action="store_true"); s.set_defaults(func=cmd_excel_learn)

    s = ex.add_parser("eval", help="纯 Python 求值，不写文件")
    s.add_argument("--skill", required=True)
    s.add_argument("--in", nargs="*", dest="inputs", metavar="K=V")
    s.add_argument("--param", nargs="*", dest="params", metavar="K=V")
    s.add_argument("--inputs-file", dest="inputs_file")
    s.set_defaults(func=cmd_excel_eval)

    s = ex.add_parser("build", help="按技能 + 输入生成 xlsx")
    s.add_argument("--skill", required=True); s.add_argument("-o", "--out", required=True)
    s.add_argument("--in", nargs="*", dest="inputs", metavar="K=V")
    s.add_argument("--param", nargs="*", dest="params", metavar="K=V")
    s.add_argument("--inputs-file", dest="inputs_file")
    s.add_argument("--json", action="store_true"); s.set_defaults(func=cmd_excel_build)

    s = ex.add_parser("compose", help="组合多个核算技能")
    s.add_argument("--skills", required=True, help="逗号分隔，如 a,b")
    s.add_argument("--map", help="a.total->b.revenue,...")
    s.add_argument("-o", "--out", required=True)
    s.add_argument("--in", nargs="*", dest="inputs", metavar="skill.key=v")
    s.add_argument("--json", action="store_true"); s.set_defaults(func=cmd_excel_compose)

    # ppt
    pp = sub.add_parser("ppt", help="相机 PPT 技能").add_subparsers(dest="sub", required=True)
    s = pp.add_parser("learn", help="从 pptx / 图片学风格")
    s.add_argument("file"); s.add_argument("--name", required=True)
    s.add_argument("--json", action="store_true"); s.set_defaults(func=cmd_ppt_learn)

    s = pp.add_parser("build", help="按大纲生成 pptx")
    s.add_argument("--theme", required=True); s.add_argument("--outline", required=True)
    s.add_argument("-o", "--out", required=True); s.add_argument("--title")
    s.add_argument("--json", action="store_true"); s.set_defaults(func=cmd_ppt_build)

    # writing
    wr = sub.add_parser("write", help="写作系统技能").add_subparsers(dest="sub", required=True)
    s = wr.add_parser("learn", help="少样本学文案风格")
    s.add_argument("samples", nargs="+"); s.add_argument("--name", required=True)
    s.add_argument("--type", help="指定文体，如 公众号推文")
    s.add_argument("--json", action="store_true"); s.set_defaults(func=cmd_write_learn)

    s = wr.add_parser("gen", help="按主题生成文案")
    s.add_argument("--style", required=True); s.add_argument("--topic", required=True)
    s.add_argument("--brief"); s.add_argument("--keywords"); s.add_argument("--words", type=int)
    s.add_argument("--audience"); s.add_argument("--points", help="以 | 分隔")
    s.add_argument("-o", "--out", default="out.md")
    s.add_argument("--print", action="store_true"); s.set_defaults(func=cmd_write_gen)

    s = wr.add_parser("score", help="对成稿做风格一致度打分")
    s.add_argument("--style", required=True); s.add_argument("--file", required=True)
    s.set_defaults(func=cmd_write_score)

    d = sub.add_parser("demo", help="端到端演示，产物落 examples/")
    d.add_argument("--fresh", action="store_true")
    d.set_defaults(func=cmd_demo)
    return p


def main(argv=None):
    args = build_parser().parse_args(argv)
    try:
        return args.func(args) or 0
    except FileNotFoundError as exc:
        die(str(exc), 2)
    except ValueError as exc:
        die(str(exc), 2)
    except SystemExit:
        raise
    except Exception:  # noqa: BLE001
        traceback.print_exc()
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
