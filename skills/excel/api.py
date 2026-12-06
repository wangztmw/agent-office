"""excel 核算技能 API —— CONTRACT.md 第 1 节规定的四个函数（+ demo）。

learn    解析 xlsx → skill spec，存 skills_store/excel/<name>.skill.json
evaluate 纯 Python 求值（formula.py 引擎），不写文件
build    按 spec + 输入生成 xlsx（公式原样写入，Excel 打开即算）
compose  多技能组合成一个工作簿（跨表联动）
demo     生成演示素材并端到端跑通
"""

from __future__ import annotations

import datetime as _dt
import json
import sys
from pathlib import Path

from core.util import SkillStore, now_iso

from . import render
from .extract import extract_spec
from .formula import Book, deps_of, topo_sort
from .xlval import format_value, is_err, ref_to_rc, split_sheet_ref

__all__ = ["learn", "evaluate", "build", "compose", "demo"]


def log(msg: str):
    print(msg, file=sys.stderr)


# --------------------------------------------------------------------------- #
# learn
# --------------------------------------------------------------------------- #


def learn(xlsx_path: str, name: str, sheet: str | None = None,
          options: dict | None = None) -> dict:
    """解析 xlsx → spec → 保存。返回 spec。"""
    if not name:
        raise ValueError("learn 需要 --name")
    spec = extract_spec(xlsx_path, name, sheet=sheet, options=options)
    SkillStore().save("excel", name, spec)
    log(f"[excel.learn] {name}: 输入 {len(spec['inputs'])} / 输出 "
        f"{len(spec['outputs'])} / 公式 {len(spec['formulas'])} / "
        f"合并 {len(spec['layout']['merges'])}")
    return spec


# --------------------------------------------------------------------------- #
# 求值
# --------------------------------------------------------------------------- #


def _book_from_specs(pairs, names: dict | None = None) -> Book:
    """[(sheet_name, spec)] → Book（单元格公式原样载入）。"""
    book = Book(names=names or {}, default_sheet=pairs[0][0])
    for sheet_name, spec in pairs:
        orig = render.spec_sheet(spec)
        book.add_sheet(sheet_name)
        for c in spec.get("cells") or []:
            formula = c.get("formula")
            if formula and orig and orig != sheet_name:
                formula = _rewrite_sheet(formula, orig, sheet_name)
            book.set_cell(sheet_name, c["ref"], value=c.get("value"),
                          formula=formula, numfmt=c.get("numfmt"))
        for p in (spec.get("params") or {}).values():
            if isinstance(p, dict) and p.get("cell"):
                book.set_cell(sheet_name, p["cell"], value=p.get("value"))
    return book


def _rewrite_sheet(formula: str, old: str, new: str) -> str:
    """把公式里的 '旧表名'! 换成 '新表名'!（单引号形式统一）。"""
    if old == new:
        return formula
    for pat in (f"'{old}'!", f"{old}!"):
        if pat in formula:
            return formula.replace(pat, f"'{new}'!")
    return formula


def _topo(spec: dict, sheet: str) -> tuple[list[str], list[str]]:
    """spec 内公式单元格拓扑序；有环抛 ValueError。"""
    formulas = {f["ref"]: f for f in spec.get("formulas") or []}
    deps = {}
    for ref, f in formulas.items():
        local = []
        for d in deps_of(f["formula"], render.spec_sheet(spec)):
            sh, cell = split_sheet_ref(d, render.spec_sheet(spec))
            if not sh or sh == render.spec_sheet(spec):
                local.append(cell)
        deps[ref] = local
    order = topo_sort(list(formulas), deps)
    return order, [f"{sheet}!{r}" for r in order]


def evaluate(spec: dict, inputs: dict) -> dict:
    """纯 Python 求值：{"outputs", "cells", "logs"}。"""
    if not isinstance(spec, dict) or "cells" not in spec:
        raise ValueError("evaluate 需要一个 skill spec dict（含 cells）")
    sheet = render.spec_sheet(spec)
    cells, values, warns = render.prepare(spec, inputs or {}, {"auto_extend_rows": True})

    book = Book(names=spec.get("names") or {}, default_sheet=sheet)
    book.add_sheet(sheet)
    for c in cells:
        f = c.get("formula")
        book.set_cell(sheet, c["ref"], value=c.get("value"), formula=f,
                      numfmt=c.get("numfmt"))
    for ref, v in values.items():
        try:
            row, col = ref_to_rc(split_sheet_ref(ref, sheet)[1])
        except ValueError:
            continue
        book.set_cell(sheet, f"{_col(col)}{row}", value=v)

    order, _ = _topo(spec, sheet)
    out_cells: dict = {}
    for ref in order:
        try:
            out_cells[ref] = book.get(sheet, ref)
        except ValueError as exc:          # 循环引用
            raise ValueError(str(exc)) from exc
    for c in cells:
        if not c.get("formula"):
            out_cells.setdefault(c["ref"], values.get(c["ref"], c.get("value")))

    outputs = {}
    for o in spec.get("outputs") or []:
        ref = o.get("cell")
        outputs[o["key"]] = _clean(out_cells.get(ref))
    logs = list(book.logs) + [w for w in warns if w.startswith("未知输入")]
    return {
        "outputs": outputs,
        "cells": {k: _clean(v) for k, v in sorted(out_cells.items(), key=_ref_key)},
        "logs": logs,
        "order": order,
    }


def _col(idx: int) -> str:
    from openpyxl.utils import get_column_letter

    return get_column_letter(idx)


def _ref_key(item):
    ref = item[0]
    try:
        r, c = ref_to_rc(ref)
        return (r, c)
    except ValueError:
        return (0, 0)


def _clean(v):
    """值 → 可 JSON 序列化。"""
    if is_err(v):
        return v.code
    if isinstance(v, list):
        return [[_clean(x) for x in row] if isinstance(row, list) else _clean(row)
                for row in v]
    if isinstance(v, (_dt.datetime, _dt.date)):
        return v.isoformat()
    if isinstance(v, float):
        if abs(v - round(v)) < 1e-12 and abs(v) < 1e15:
            return int(round(v))
        return round(v, 8)          # 抹掉浮点尾巴（5357.5599999999995 → 5357.56）
    return v


# --------------------------------------------------------------------------- #
# build
# --------------------------------------------------------------------------- #


def build(spec: dict, inputs: dict, out_path: str, options: dict | None = None) -> dict:
    """按 spec + 输入生成 xlsx，公式原样写入。返回 {"outputs","warnings","path"}。"""
    if not isinstance(spec, dict) or "cells" not in spec:
        raise ValueError("build 需要一个 skill spec dict（含 cells）")
    if not out_path:
        raise ValueError("build 需要 -o 输出路径")
    report = render.build_workbook(spec, inputs or {}, out_path, options)
    log(f"[excel.build] → {out_path}  " +
        ", ".join(f"{k}={v}" for k, v in (report.get("outputs") or {}).items()))
    return report


# --------------------------------------------------------------------------- #
# compose
# --------------------------------------------------------------------------- #


def _parse_links(mapping) -> list[dict]:
    """dict / str / None → [{"from","to"}]。"""
    if not mapping:
        return []
    links = []
    if isinstance(mapping, str):
        for chunk in mapping.split(","):
            chunk = chunk.strip()
            if not chunk:
                continue
            if "->" not in chunk:
                raise ValueError(f"mapping 片段需要 from->to: {chunk}")
            a, b = (x.strip() for x in chunk.split("->", 1))
            links.append({"from": a, "to": b})
    elif isinstance(mapping, dict):
        for item in mapping.get("links") or []:
            links.append({"from": str(item["from"]), "to": str(item["to"])})
    else:
        raise ValueError("mapping 只接受 dict 或 'a.x->b.y, ...' 字符串")
    for l in links:
        if "." not in l["from"] or "." not in l["to"]:
            raise ValueError(f"link 需要 skill.key 形式: {l}")
    return links


def compose(specs: list[dict], mapping, out_path: str,
            pipeline_inputs: dict | None = None) -> dict:
    """多表组合：每 spec 一个 sheet，按 mapping 把上游 outputs 接到下游 inputs。"""
    if not specs:
        raise ValueError("compose 至少需要一个 spec")
    if not out_path:
        raise ValueError("compose 需要 -o 输出路径")
    opts = getattr(compose, "options", None) or {}
    links = _parse_links(mapping)
    pipeline_inputs = dict(pipeline_inputs or {})

    # 1. 名字去重（≤31，Excel sheet 名限制）
    names: list[str] = []
    seen: set[str] = set()
    for i, spec in enumerate(specs):
        base = render.spec_name(spec, f"Skill{i + 1}")
        cand, k = base, 2
        while cand.lower() in seen:
            cand = f"{base[:28]}_{k}"
            k += 1
        seen.add(cand.lower())
        names.append(cand[:31])
    by_name = {names[i]: specs[i] for i in range(len(specs))}

    # 2. 链接 → 依赖图，拓扑排序决定 sheet 顺序
    deps: dict[str, list[str]] = {n: [] for n in names}
    warnings: list[str] = []
    resolved: list[dict] = []
    for l in links:
        src_skill, src_key = l["from"].rsplit(".", 1)
        dst_skill, dst_key = l["to"].rsplit(".", 1)
        if src_skill not in by_name or dst_skill not in by_name:
            warnings.append(f"link {l['from']}->{l['to']} 的 skill 不在本次组合中，忽略")
            continue
        if src_skill == dst_skill:
            warnings.append(f"link {l['from']}->{l['to']} 在同表内，忽略")
            continue
        deps[dst_skill].append(src_skill)
        dst_spec = by_name[dst_skill]
        dst_input = next((i for i in dst_spec.get("inputs") or [] if i["key"] == dst_key), None)
        src_out = next((o for o in by_name[src_skill].get("outputs") or []
                        if o["key"] == src_key), None)
        if dst_input is None:
            warnings.append(f"{dst_skill} 没有输入 {dst_key}，link 忽略")
            continue
        if src_out is None:
            warnings.append(f"{src_skill} 没有输出 {src_key}，link 忽略")
            continue
        resolved.append({"from": l["from"], "to": l["to"], "src_cell": src_out["cell"],
                         "dst_cell": dst_input["cell"], "src_skill": src_skill,
                         "dst_skill": dst_skill, "dst_input": dst_key})
    order = topo_sort(names, deps)

    # 3. 逐表求值（上游 outputs 覆盖下游 inputs）
    link_mode = opts.get("link_mode") or "constant"
    book = _book_from_specs([(n, by_name[n]) for n in order])
    outs_by_skill: dict[str, dict] = {}
    for name in order:
        spec = by_name[name]
        overrides = {}
        for key, v in pipeline_inputs.items():
            if "." in key:
                sk, kk = key.rsplit(".", 1)
                if sk == name:
                    overrides[kk] = v
        for link in resolved:
            if link["dst_skill"] != name:
                continue
            val = (outs_by_skill.get(link["src_skill"]) or {}).get(
                link["from"].rsplit(".", 1)[1])
            if val is None:
                warnings.append(f"{link['from']} 无值，{link['to']} 沿用默认")
                continue
            overrides[link["to"].rsplit(".", 1)[1]] = val
        if not any(k in overrides for k in
                   [i["key"] for i in spec.get("inputs") or []]):
            overrides.setdefault("__none__", None)
            overrides.pop("__none__")
        _write_inputs(book, name, spec, overrides)
        outs_by_skill[name] = _eval_sheet(book, spec, name, warnings)

    # 4. 落盘
    from openpyxl import Workbook

    out = Path(out_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    wb.remove(wb.active)
    sheet_reports = []
    for name in order:
        spec = by_name[name]
        link_cells = {}
        if link_mode == "formula":
            for link in resolved:
                if link["dst_skill"] != name:
                    continue
                src_sheet = link["src_skill"]
                link_cells[link["dst_cell"]] = f"'{src_sheet}'!{link['src_cell']}"
        res = render.write_spec_sheet(wb, _retarget(spec, name), _inputs_for(name, spec,
                                                                           resolved,
                                                                           outs_by_skill,
                                                                           pipeline_inputs),
                                      name, {"sheet_name": name,
                                             "auto_extend_rows": True,
                                             "link_mode": link_mode}
                                      | ({"mark_inputs": True}),
                                      links=link_cells)
        warnings.extend(f"[{name}] {w}" for w in res["warnings"])
        sheet_reports.append({"name": name, "outputs": outs_by_skill.get(name) or {},
                              "input_keys": [i["key"] for i in spec.get("inputs") or []]})
    wb.save(out)

    report_links = [{"from": l["from"], "to": l["to"],
                     "from_cell": l["src_cell"], "to_cell": l["dst_cell"],
                     "mode": link_mode} for l in resolved]
    log(f"[excel.compose] → {out_path}  sheets={order}  links={len(report_links)}")
    return {"sheets": sheet_reports, "links": report_links, "warnings": warnings,
            "path": str(out), "order": order}


def _retarget(spec: dict, sheet_name: str) -> dict:
    """compose 时把 spec 的源 sheet 名换成新 sheet 名（公式里的跨表引用同步改）。"""
    orig = render.spec_sheet(spec)
    spec2 = json.loads(json.dumps(spec, default=str))
    spec2.setdefault("source", {})["sheet"] = sheet_name
    if orig and orig != sheet_name:
        for c in spec2.get("cells") or []:
            if c.get("formula"):
                c["formula"] = _rewrite_sheet(c["formula"], orig, sheet_name)
        for f in spec2.get("formulas") or []:
            f["formula"] = _rewrite_sheet(f["formula"], orig, sheet_name)
    return spec2


def _write_inputs(book: Book, sheet: str, spec: dict, overrides: dict):
    cells, values, _w = render.prepare(spec, overrides, {"auto_extend_rows": True})
    for ref, v in values.items():
        try:
            row, col = ref_to_rc(split_sheet_ref(ref, sheet)[1])
        except ValueError:
            continue
        book.set_cell(sheet, f"{_col(col)}{row}", value=v)


def _inputs_for(name, spec, resolved, outs_by_skill, pipeline_inputs) -> dict:
    out = {}
    for link in resolved:
        if link["dst_skill"] != name:
            continue
        val = (outs_by_skill.get(link["src_skill"]) or {}).get(link["from"].rsplit(".", 1)[1])
        if val is not None:
            out[link["to"].rsplit(".", 1)[1]] = val
    for key, v in pipeline_inputs.items():
        if "." in key:
            sk, kk = key.rsplit(".", 1)
            if sk == name:
                out[kk] = v
    return out


def _eval_sheet(book: Book, spec: dict, sheet: str, warnings: list) -> dict:
    order, _ = _topo(spec, sheet)
    cells = {}
    for ref in order:
        cells[ref] = book.get(sheet, ref)
    outs = {}
    for o in spec.get("outputs") or []:
        outs[o["key"]] = _clean(cells.get(o["cell"]))
    for ref, v in cells.items():
        if is_err(v):
            warnings.append(f"[{sheet}] {ref} → {v.code}")
    return outs


# --------------------------------------------------------------------------- #
# demo
# --------------------------------------------------------------------------- #

SALES_ROWS = [
    ("A 型电源适配器", 120.0, 8, 0.05, 0.13),
    ("B 型控制模块", 260.0, 5, 0.10, 0.13),
    ("C 型传感器", 88.5, 12, 0.00, 0.13),
    ("D 型机箱", 420.0, 3, 0.08, 0.13),
]
BUDGET_ROWS = [
    ("研发", 180000.0, 0.0),
    ("市场", 120000.0, 0.0),
    ("运营", 90000.0, 0.0),
    ("行政", 45000.0, 0.0),
]


def make_sales_xlsx(path: Path) -> Path:
    """生成销售提成演示表：合并标题、百分比格式、SUM/IF 嵌套。"""
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    ws = wb.active
    ws.title = "销售提成"
    thin = Side(style="thin", color="B0B0B0")

    ws["A1"] = "销售提成核算表（模板）"
    ws.merge_cells("A1:G1")
    ws["A1"].font = Font(bold=True, size=16, color="1F3864")
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws["A1"].fill = PatternFill("solid", start_color="DCE6F1", end_color="DCE6F1")
    ws.row_dimensions[1].height = 30

    ws["A2"] = "月份：2024-06    编制：财务部"
    ws.merge_cells("A2:G2")
    ws["A2"].alignment = Alignment(horizontal="left")
    ws["A2"].font = Font(size=10, italic=True, color="595959")

    headers = ["产品", "单价", "数量", "折扣率", "税率", "金额", "税后合计"]
    for j, h in enumerate(headers, 1):
        c = ws.cell(row=3, column=j, value=h)
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", start_color="4472C4", end_color="4472C4")
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = Border(left=thin, right=thin, top=thin, bottom=thin)

    first, last = 4, 4 + len(SALES_ROWS) - 1
    for i, (pname, price, qty, disc, tax) in enumerate(SALES_ROWS):
        r = first + i
        ws.cell(row=r, column=1, value=pname)
        ws.cell(row=r, column=2, value=price).number_format = '¥#,##0.00'
        ws.cell(row=r, column=3, value=qty).number_format = '0'
        ws.cell(row=r, column=4, value=disc).number_format = '0.00%'
        ws.cell(row=r, column=5, value=tax).number_format = '0.00%'
        ws.cell(row=r, column=6, value=f"=ROUND(B{r}*C{r}*(1-D{r}),2)").number_format = '¥#,##0.00'
        ws.cell(row=r, column=7,
                value=f"=ROUND(F{r}*(1+E{r}),2)").number_format = '¥#,##0.00'
        for j in range(1, 8):
            cell = ws.cell(row=r, column=j)
            cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)
            if j in (2, 3, 4, 5):
                cell.fill = PatternFill("solid", start_color="FFF2CC", end_color="FFF2CC")
        for j in range(2, 8):
            ws.cell(row=r, column=j).alignment = Alignment(horizontal="right")

    total_row = last + 1
    ws.cell(row=total_row, column=1, value="合计")
    ws.cell(row=total_row, column=6, value=f"=SUM(F{first}:F{last})").number_format = '¥#,##0.00'
    ws.cell(row=total_row, column=7, value=f"=SUM(G{first}:G{last})").number_format = '¥#,##0.00'
    for j in range(1, 8):
        c = ws.cell(row=total_row, column=j)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", start_color="E2EFDA", end_color="E2EFDA")
        c.border = Border(left=thin, right=thin, top=thin, bottom=thin)

    bonus_row = total_row + 1
    ws.cell(row=bonus_row, column=1, value="提成比例")
    ws.cell(row=bonus_row, column=2, value=0.03).number_format = '0.00%'
    ws.cell(row=bonus_row, column=6, value="提成额")
    ws.cell(row=bonus_row, column=7,
            value=f'=IF(G{total_row}>5000,ROUND(G{total_row}*B{bonus_row},2),0)')
    ws.cell(row=bonus_row, column=7).number_format = '¥#,##0.00'
    ws.cell(row=bonus_row, column=7).font = Font(bold=True)
    for j in (2,):
        ws.cell(row=bonus_row, column=j).fill = PatternFill(
            "solid", start_color="FFF2CC", end_color="FFF2CC")

    widths = {"A": 22, "B": 14, "C": 10, "D": 11, "E": 10, "F": 14, "G": 15}
    for k, v in widths.items():
        ws.column_dimensions[k].width = v
    ws.freeze_panes = "A4"
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    return path


def make_budget_xlsx(path: Path) -> Path:
    """生成预算表：预算/实际/执行率，收入由上游销售传入。"""
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    wb = Workbook()
    ws = wb.active
    ws.title = "预算"
    thin = Side(style="thin", color="B0B0B0")

    ws["A1"] = "部门预算执行表"
    ws.merge_cells("A1:E1")  # 标题跨 5 列
    ws["A1"].font = Font(bold=True, size=15, color="1F3864")
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws["A1"].fill = PatternFill("solid", start_color="E2EFDA", end_color="E2EFDA")
    ws.row_dimensions[1].height = 28

    ws["A2"] = "收入（来自销售）"
    ws["A2"].font = Font(bold=True)
    ws["B2"] = 0
    ws["B2"].number_format = '¥#,##0'
    ws["B2"].fill = PatternFill("solid", start_color="FFF2CC", end_color="FFF2CC")
    ws["C2"] = "← 由 sales-commission.total 联动"
    ws["C2"].font = Font(size=9, italic=True, color="808080")

    for j, h in enumerate(["部门", "预算", "实际", "差异", "执行率"], 1):
        c = ws.cell(row=3, column=j, value=h)
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", start_color="548235", end_color="548235")
        c.alignment = Alignment(horizontal="center")
        c.border = Border(left=thin, right=thin, top=thin, bottom=thin)

    first = 4
    for i, (dept, budget, actual) in enumerate(BUDGET_ROWS):
        r = first + i
        ws.cell(row=r, column=1, value=dept)
        ws.cell(row=r, column=2, value=budget).number_format = '¥#,##0'
        if dept == "市场":
            # 市场投入随销售收入联动
            ws.cell(row=r, column=3, value=f"=ROUND($B$2*0.25,2)")
        else:
            ws.cell(row=r, column=3, value=actual)
        ws.cell(row=r, column=3).number_format = '¥#,##0'
        ws.cell(row=r, column=4, value=f"=B{r}-C{r}").number_format = '¥#,##0'
        ws.cell(row=r, column=5,
                value=f'=IF(B{r}=0,0,C{r}/B{r})').number_format = '0.0%'
        for j in range(1, 6):
            cell = ws.cell(row=r, column=j)
            cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)
            if j == 3:
                cell.fill = PatternFill("solid", start_color="FFF2CC", end_color="FFF2CC")

    last = first + len(BUDGET_ROWS) - 1
    trow = last + 1
    ws.cell(row=trow, column=1, value="合计")
    ws.cell(row=trow, column=2, value=f"=SUM(B{first}:B{last})").number_format = '¥#,##0'
    ws.cell(row=trow, column=3, value=f"=SUM(C{first}:C{last})").number_format = '¥#,##0'
    ws.cell(row=trow, column=4, value=f"=B{trow}-C{trow}").number_format = '¥#,##0'
    ws.cell(row=trow, column=5, value=f"=IF(B{trow}=0,0,C{trow}/B{trow})").number_format = '0.0%'
    for j in range(1, 6):
        c = ws.cell(row=trow, column=j)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", start_color="E2EFDA", end_color="E2EFDA")
        c.border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for k, v in {"A": 14, "B": 16, "C": 16, "D": 14, "E": 12}.items():
        ws.column_dimensions[k].width = v
    ws.freeze_panes = "A4"
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    return path


def demo(dir: str = "examples") -> dict:
    """生成 3 个演示素材并端到端跑通。"""
    base = Path(dir)
    excel_dir = base / "excel" if (base / "excel").exists() or base.name != "excel" else base
    excel_dir.mkdir(parents=True, exist_ok=True)
    artifacts: list[str] = []
    checks: list[str] = []

    # 1. 素材
    sales = make_sales_xlsx(excel_dir / "sales_commission.xlsx")
    budget = make_budget_xlsx(excel_dir / "budget.xlsx")
    artifacts += [str(sales), str(budget)]

    # 2. 学技能
    sales_spec = learn(str(sales), "sales-commission")
    budget_spec = learn(str(budget), "budget")
    checks.append(f"learn sales: 输入 {len(sales_spec['inputs'])} / 输出 "
                  f"{len(sales_spec['outputs'])} / 公式 {len(sales_spec['formulas'])} / "
                  f"合并 {len(sales_spec['layout']['merges'])}")
    if len(sales_spec["inputs"]) < 4:
        raise ValueError(f"demo 自检失败: sales 输入维度只有 {len(sales_spec['inputs'])} 个 (<4)")
    if len(sales_spec["formulas"]) < 3:
        raise ValueError(f"demo 自检失败: sales 公式只有 {len(sales_spec['formulas'])} 条 (<3)")
    if not sales_spec["layout"]["merges"]:
        raise ValueError("demo 自检失败: 未识别到合并标题行")
    checks.append("sales 识别 ≥4 输入 / ≥3 公式 / 合并标题 → OK")

    # 3. 换输入重建 + 手算对照
    new_inputs = {"unit_price": 150.0, "quantity": 10, "discount_rate": 0.1, "tax_rate": 0.13}
    out1 = excel_dir / "sales_commission_filled.xlsx"
    rep = build(sales_spec, new_inputs, str(out1), {"attach_report": True})
    artifacts.append(str(out1))
    # 手算：第 1 行用新输入，其余沿用模板
    rows = [(150.0, 10, 0.10, 0.13)] + [(p_, q_, d_, t_) for _, p_, q_, d_, t_ in SALES_ROWS[1:]]
    amounts = [round(p_ * q_ * (1 - d), 2) for p_, q_, d, _t in rows]
    totals = [round(a * (1 + t), 2) for a, (_p, _q, _d, t) in zip(amounts, rows)]
    expect_amount = round(sum(amounts), 2)
    expect_total = round(sum(totals), 2)
    got = rep["outputs"]
    checks.append(f"build 手算对照: total_amount={got.get('total_amount')} (期望 {expect_amount}) / "
                  f"total={got.get('total')} (期望 {expect_total}) / "
                  f"commission={got.get('commission')} "
                  f"(期望 {round(expect_total * 0.03, 2)})")
    for key, want in (("total_amount", expect_amount), ("total", expect_total)):
        if got.get(key) is None or abs(float(got[key]) - want) > 0.01:
            raise ValueError(f"demo 自检失败: {key}={got.get(key)} != {want}")

    # 4. compose 两个技能
    out2 = excel_dir / "composed_budget.xlsx"
    links = [{"from": "sales-commission.total", "to": "budget.revenue"}]
    comp = compose([sales_spec, budget_spec], {"links": links}, str(out2))
    artifacts.append(str(out2))
    checks.append(f"compose: sheets={[s['name'] for s in comp['sheets']]} "
                  f"links={len(comp['links'])} warnings={len(comp['warnings'])}")
    checks.append("第三个素材: 预算表已 compose 进 "
                  f"{out2.name}（销售→预算联动）")

    return {"artifacts": artifacts, "checks": checks}
