"""excel 技能测试：公式求值器 / learn / evaluate / build / compose / demo。

跑法：
    python3 tests/test_excel.py          # 自带 runner，无 pytest 也能跑
    python3 -m pytest -q tests/test_excel.py
"""

from __future__ import annotations

import json
import sys
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

import _bootstrap  # noqa: E402  (隔离技能库)

from openpyxl import load_workbook                      # noqa: E402

from core.util import SkillStore                          # noqa: E402
from skills.excel import api, render                    # noqa: E402
from skills.excel.formula import (Book, deps_of, parse_formula,  # noqa: E402
                                 shift_formula, topo_sort)
from skills.excel.xlval import Err, err, is_err          # noqa: E402

TMP = Path(tempfile.mkdtemp(prefix="excel-test-"))
PASS, FAIL = [], []


def check(name, cond, detail=""):
    if cond:
        PASS.append(name)
    else:
        FAIL.append(f"{name} :: {detail}")
        print(f"  ✗ {name}  {detail}")


def near(a, b, tol=1e-6):
    try:
        return abs(float(a) - float(b)) <= tol
    except (TypeError, ValueError):
        return False


# --------------------------------------------------------------------------- #
# 1. 公式求值器（手算对照）
# --------------------------------------------------------------------------- #


def sheet(values: dict, sheet_name="Sheet1") -> Book:
    b = Book(default_sheet=sheet_name)
    for ref, v in values.items():
        b.set_cell(sheet_name, ref, v)
    return b


def test_formula_engine():
    """16 个手算断言，覆盖 ROUND/IF/VLOOKUP/SUMIF/百分比/跨表。"""
    b = sheet({"A1": 10, "A2": 20, "A3": 30, "B1": 2, "B2": 3, "B3": 4,
               "C1": "苹果", "C2": "香蕉", "C3": "苹果"})
    ev = lambda f: b.eval_formula(f, "Sheet1")   # noqa: E731

    # 1-4 四则 / 括号 / 幂 / 一元负号（Excel 语义：-2^2 = 4）
    check("SUM 区域", near(ev("=SUM(A1:A3)"), 60))
    check("运算优先级", near(ev("=(A1+A2)*3-A3/3"), 80))
    check("幂与负号", near(ev("=-2^2"), 4))
    check("左结合幂", near(ev("=2^3^2"), 64))

    # 5-7 ROUND 家族（手算：10/3=3.3333…）
    check("ROUND 2 位", near(ev("=ROUND(A1/3,2)"), 3.33))
    check("ROUNDUP", near(ev("=ROUNDUP(2.001,2)"), 2.01))
    check("ROUNDDOWN", near(ev("=ROUNDDOWN(2.009,2)"), 2.0))

    # 8-10 百分比 / 文本拼接 / 比较
    check("百分比后缀", near(ev("=A1*13%"), 1.3))
    check("百分比格式化", ev('=TEXT(0.135,"0.0%")') == "13.5%")
    check("& 拼接", ev('="共"&A1&"件"') == "共10件")

    # 11-13 IF / 嵌套 IF / IFERROR
    check("IF 真分支", ev('=IF(A2>15,"大","小")') == "大")
    check("IF 嵌套", ev('=IF(A1>100,"A",IF(A2>15,"B","C"))') == "B")
    check("IFERROR 捕获除零", near(ev("=IFERROR(1/0,99)"), 99))

    # 14-16 SUMIF / COUNTIF / SUMPRODUCT
    check("SUMIF 条件求和", near(ev('=SUMIF(A1:A3,">15")'), 50))
    check("COUNTIF 计数", near(ev('=COUNTIF(C1:C3,"苹果")'), 2))
    check("SUMPRODUCT 乘积和", near(ev("=SUMPRODUCT(A1:A3,B1:B3)"), 10 * 2 + 20 * 3 + 30 * 4))

    # 17-19 VLOOKUP / INDEX+MATCH / 数组广播
    b.set_cell("Sheet1", "D1", "苹果"); b.set_cell("Sheet1", "E1", 7.5)
    b.set_cell("Sheet1", "D2", "香蕉"); b.set_cell("Sheet1", "E2", 4.2)
    check("VLOOKUP 精确", near(ev('=VLOOKUP("香蕉",D1:E2,2,FALSE)'), 4.2))
    check("INDEX+MATCH", near(ev('=INDEX(E1:E2,MATCH("苹果",D1:D2,0))'), 7.5))
    check("区域广播", near(ev("=SUM(A1:A3*B1:B3)"), 200))

    # 20-22 跨表 / 绝对引用 / 错误传播
    b.add_sheet("Sheet 2")
    b.set_cell("Sheet 2", "B2", 7)
    check("跨表引用", near(ev("='Sheet 2'!B2*2"), 14))
    b.set_cell("Sheet1", "Z1", 5)
    check("绝对引用", near(ev("=$Z$1*2"), 10))
    missing = ev("=SUM(Q1:Q3)/0")
    check("错误值传播", is_err(missing) and missing.code == "#DIV/0!", repr(missing))

    # 23 未实现函数 → #NAME? + 日志
    b.logs.clear()
    got = b.eval_formula("=NONEXISTENTFN(1)", "Sheet1")
    check("未实现函数", is_err(got) and got.code == "#NAME?" and
          "unsupported:NONEXISTENTFN" in b.logs, f"{got} {b.logs}")

    # 24 逻辑函数与区域
    check("AND 区域", ev("=AND(A1>5,A2>15)") is True)
    check("OR 短路", ev("=OR(A1>100,A2>15)") is True)
    check("NOT", ev("=NOT(FALSE)") is True)

    # 25 财务/统计常见函数不报错
    check("PMT 符号", near(ev("=PMT(0.05,10,10000)"), -1295.04574965456, 1e-9))
    check("MEDIAN 奇数个", near(ev("=MEDIAN(A1:A3)"), 20))
    check("除零 → #DIV/0!", is_err(ev("=A1/0")))


def test_deps_and_topo():
    deps = deps_of("=SUM(A1:B2)+$C$3+'Sheet 2'!D4", "Sheet1")
    # deps_of 会给本表引用加上 sheet 前缀，便于跨表统一处理
    check("依赖展开", deps == ["Sheet1!A1", "Sheet1!B1", "Sheet1!A2",
                              "Sheet1!B2", "Sheet1!C3", "Sheet 2!D4"], str(deps))
    order = topo_sort(["C", "A", "B"], {"C": ["B"], "B": ["A"], "A": []})
    check("拓扑序", order == ["A", "B", "C"], str(order))
    try:
        topo_sort(["A", "B"], {"A": ["B"], "B": ["A"]})
        check("环检测", False, "未抛异常")
    except ValueError as exc:
        check("环检测", "循环" in str(exc), str(exc))
    check("公式平移", shift_formula("=A1+B$2*SUM(C3:C4)", {3: 5, 4: 6})
          == "=A1+B$2*SUM(C5:C6)", shift_formula("=A1+B$2*SUM(C3:C4)", {3: 5, 4: 6}))
    check("解析不炸", parse_formula("=SUM(A1:A3)")[0] == "call")


def test_circular_reference():
    b = sheet({"A1": None, "A2": None})
    b.set_cell("Sheet1", "A1", formula="=A2+1")
    b.set_cell("Sheet1", "A2", formula="=A1+1")
    try:
        b.eval_formula("=A1", "Sheet1")
        check("循环引用报错", False, "未抛异常")
    except ValueError as exc:
        check("循环引用报错", "循环" in str(exc), str(exc))


# --------------------------------------------------------------------------- #
# 2. learn
# --------------------------------------------------------------------------- #


def test_learn():
    src = TMP / "sales_commission.xlsx"
    api.make_sales_xlsx(src)
    spec = api.learn(str(src), "t-sales")

    check("spec kind", spec["kind"] == "excel-calculation")
    check("sheet 名", spec["source"]["sheet"] == "销售提成", spec["source"])
    check("≥4 个输入", len(spec["inputs"]) >= 4, str([i["key"] for i in spec["inputs"]]))
    check("≥3 条公式", len(spec["formulas"]) >= 3, str(len(spec["formulas"])))
    check("合并标题行", len(spec["layout"]["merges"]) >= 1, str(spec["layout"]["merges"]))
    keys = [i["key"] for i in spec["inputs"]]
    check("key 唯一", len(keys) == len(set(keys)), str(keys))
    check("key snake_case", all(k.islower() and " " not in k for k in keys), str(keys))
    check("unit_price 存在", "unit_price" in keys, str(keys))
    check("label 是中文表头", any(i["label"] == "单价" for i in spec["inputs"]),
          str([i["label"] for i in spec["inputs"]]))
    check("dtype percent", any(i["dtype"] == "percent" for i in spec["inputs"]),
          str([i["dtype"] for i in spec["inputs"]]))
    check("range 维度", any(i.get("range") for i in spec["inputs"]),
          str([i.get("range") for i in spec["inputs"]]))
    check("range 成员齐全", all(len(i["members"]) >= 4 for i in spec["inputs"]
                                if i.get("range")),
          str([len(i.get("members") or []) for i in spec["inputs"]]))
    check("输出含合计", any(o["label"] == "合计" for o in spec["outputs"]),
          str([o["label"] for o in spec["outputs"]]))
    check("公式保留原始语法", all(f["formula"].startswith("=") for f in spec["formulas"]))
    check("公式有依赖", any(f["deps"] for f in spec["formulas"]))
    check("numfmt 保留", any(c.get("numfmt") == "¥#,##0.00" for c in spec["cells"]),
          str([c.get("numfmt") for c in spec["cells"] if c.get("numfmt")][:5]))
    check("合并进 layout", "A1:G1" in spec["layout"]["merges"], str(spec["layout"]["merges"]))
    check("列宽识别", len(spec["layout"]["col_widths"]) >= 5,
          str(spec["layout"]["col_widths"]))
    check("冻结识别", spec["layout"]["freeze"] == "A4", str(spec["layout"]["freeze"]))

    stored = SkillStore().path_for("excel", "t-sales")
    check("已落盘", stored.exists())
    if stored.exists():
        data = json.loads(stored.read_text(encoding="utf-8"))
        check("落盘可反序列化", data["name"] == "t-sales" and len(data["cells"]) > 0)

    # 异常路径
    try:
        api.learn(str(TMP / "nope.xlsx"), "x")
        check("learn 缺文件报错", False, "未抛异常")
    except ValueError as exc:
        check("learn 缺文件报错", "不存在" in str(exc), str(exc))
    try:
        api.learn(str(src), "x", sheet="不存在的表")
        check("learn 缺 sheet 报错", False, "未抛异常")
    except ValueError as exc:
        check("learn 缺 sheet 报错", "工作表不存在" in str(exc), str(exc))
    return spec


# --------------------------------------------------------------------------- #
# 3. evaluate
# --------------------------------------------------------------------------- #


def test_evaluate(spec):
    r = api.evaluate(spec, {"unit_price": 120, "quantity": 8})
    outs = r["outputs"]
    check("evaluate 有 outputs", bool(outs), str(outs))
    check("evaluate 有 cells", len(r["cells"]) > 10, str(len(r["cells"])))
    # 手算：B4=120, C4=8, D4=5% → F4=ROUND(120*8*0.95,2)=912
    check("evaluate 首行金额手算", near(r["cells"].get("F4"), 912), str(r["cells"].get("F4")))
    check("evaluate 首行税后手算", near(r["cells"].get("G4"), round(912 * 1.13, 2)),
          str(r["cells"].get("G4")))
    check("input 被覆盖", near(r["cells"].get("B4"), 120), str(r["cells"].get("B4")))
    check("其它行保持默认", near(r["cells"].get("B5"), 260), str(r["cells"].get("B5")))

    # 列表输入 → 逐行覆盖
    r2 = api.evaluate(spec, {"unit_price": [100, 200, 300, 400]})
    check("列表输入逐行", near(r2["cells"].get("B7"), 400), str(r2["cells"].get("B7")))

    # 未知输入只警告不炸
    r3 = api.evaluate(spec, {"不存在的key": 1})
    check("未知输入 warning", any("未知输入" in x for x in r3["logs"]), str(r3["logs"]))

    try:
        api.evaluate({"no_cells": 1}, {})
        check("evaluate 非法 spec 报错", False, "未抛异常")
    except ValueError as exc:
        check("evaluate 非法 spec 报错", "spec" in str(exc), str(exc))


# --------------------------------------------------------------------------- #
# 4. build（含结构自检）
# --------------------------------------------------------------------------- #


def test_build(spec):
    out = TMP / "built.xlsx"
    rep = api.build(spec, {"unit_price": 150, "quantity": 10}, str(out))
    check("build 生成文件", out.exists(), str(out))
    check("build path", rep["path"] == str(out), str(rep.get("path")))
    check("build outputs", bool(rep["outputs"]), str(rep["outputs"]))
    check("build 自检无 FAIL", not any(c.startswith("FAIL") for c in rep["checks"]),
          str(rep["checks"]))

    ws = load_workbook(out)["销售提成"]
    check("重建 sheet 名", ws.title == "销售提成")
    check("合并区域数", len(ws.merged_cells.ranges) >= 1, str(ws.merged_cells.ranges))
    check("列宽还原", abs((ws.column_dimensions["A"].width or 0) - 22) < 0.5,
          str(ws.column_dimensions["A"].width))
    check("冻结还原", ws.freeze_panes == "A4", str(ws.freeze_panes))
    check("货币 numfmt", ws["B4"].number_format == "¥#,##0.00", ws["B4"].number_format)
    check("百分比 numfmt", ws["D4"].number_format == "0.00%", ws["D4"].number_format)
    check("输入值已写入", near(ws["B4"].value, 150), str(ws["B4"].value))
    check("公式原样写入", ws["F4"].value == "=ROUND(B4*C4*(1-D4),2)", str(ws["F4"].value))
    check("SUM 公式写入", str(ws["F8"].value).startswith("=SUM("), str(ws["F8"].value))
    check("标题加粗", ws["A1"].font.bold is True)
    check("标题填充", ws["A1"].fill.start_color.rgb in ("FFDCE6F1", "DCE6F1"),
          str(ws["A1"].fill.start_color.rgb))
    check("标题居中", ws["A1"].alignment.horizontal == "center")
    check("表头加粗", ws["A3"].font.bold is True)

    # attach_report
    out2 = TMP / "built_report.xlsx"
    api.build(spec, {}, str(out2), {"attach_report": True})
    wb2 = load_workbook(out2)
    check("attach_report sheet", "计算结果" in wb2.sheetnames, str(wb2.sheetnames))

    # 扩行：给 6 个数量（模板 4 行）
    out3 = TMP / "built_extend.xlsx"
    rep3 = api.build(spec, {"quantity": [10, 20, 30, 40, 50, 60],
                            "unit_price": [1, 2, 3, 4, 5, 6]}, str(out3))
    ws3 = load_workbook(out3)["销售提成"]
    check("扩行提示", any("扩行" in w for w in rep3["warnings"]), str(rep3["warnings"]))
    check("扩行写入第 9 行", near(ws3["B9"].value, 6), str(ws3["B9"].value))
    check("扩行公式平移", str(ws3["F9"].value) == "=ROUND(B9*C9*(1-D9),2)",
          str(ws3["F9"].value))
    check("扩行合计重算", near(ws3["C9"].value, 60), str(ws3["C9"].value))

    try:
        api.build(spec, {}, "")
        check("build 缺路径报错", False, "未抛异常")
    except ValueError as exc:
        check("build 缺路径报错", "路径" in str(exc), str(exc))


# --------------------------------------------------------------------------- #
# 5. compose
# --------------------------------------------------------------------------- #


def test_compose(sales_spec):
    bsrc = TMP / "budget.xlsx"
    api.make_budget_xlsx(bsrc)
    budget_spec = api.learn(str(bsrc), "t-budget")
    check("budget 有 actual 输入", any(i["key"] == "actual" for i in budget_spec["inputs"])
          or any(i["key"] == "expense" for i in budget_spec["inputs"]),
          str([i["key"] for i in budget_spec["inputs"]]))

    out = TMP / "composed.xlsx"
    rep = api.compose([sales_spec, budget_spec],
                      "t-sales.total->t-budget.revenue", str(out))
    check("compose 生成文件", out.exists(), str(out))
    names = [s["name"] for s in rep["sheets"]]
    check("compose sheet 顺序", names == ["t-sales", "t-budget"], str(names))
    check("compose link 解析", len(rep["links"]) == 1, str(rep["links"]))
    wb = load_workbook(out)
    check("两个 sheet 都在", set(names).issubset(set(wb.sheetnames)), str(wb.sheetnames))
    total = (rep["sheets"][0]["outputs"] or {}).get("total")
    check("上游有 total", total is not None, str(rep["sheets"][0]["outputs"]))

    # dict 形式 + 常量联动：预算表 B2（收入）应等于上游 total
    ws_b = wb["t-budget"]
    check("下游 input 被上游覆盖", near(ws_b["B2"].value, total),
          f"{ws_b['B2'].value} vs {total}")

    # formula 模式 → 写跨表公式
    out2 = TMP / "composed_formula.xlsx"
    api.compose.options = {"link_mode": "formula"}
    try:
        rep2 = api.compose([sales_spec, budget_spec],
                           {"links": [{"from": "t-sales.total", "to": "t-budget.revenue"}]},
                           str(out2))
    finally:
        api.compose.options = None
    wb2 = load_workbook(out2)
    val = wb2["t-budget"]["B2"].value
    check("formula 模式写跨表公式", isinstance(val, str) and val.startswith("=") and
          "t-sales" in val, str(val))
    check("formula 模式 links mode", rep2["links"][0]["mode"] == "formula", str(rep2["links"]))

    # 错误 mapping
    try:
        api.compose([sales_spec], "bogus", str(TMP / "x.xlsx"))
        check("compose 非法 mapping 报错", False, "未抛异常")
    except ValueError as exc:
        check("compose 非法 mapping 报错", "from->to" in str(exc), str(exc))


# --------------------------------------------------------------------------- #
# 6. demo
# --------------------------------------------------------------------------- #


def test_demo():
    d = TMP / "demo_examples"
    rep = api.demo(str(d))
    check("demo 三个素材", len(rep["artifacts"]) >= 3, str(rep["artifacts"]))
    check("demo checks 非空", len(rep["checks"]) >= 4, str(rep["checks"]))
    for p in rep["artifacts"]:
        check(f"demo 产物存在 {Path(p).parent.name}/{Path(p).name}", Path(p).exists(), p)


# --------------------------------------------------------------------------- #
# runner
# --------------------------------------------------------------------------- #


def main():
    print("== 公式求值器 ==")
    test_formula_engine()
    test_deps_and_topo()
    test_circular_reference()
    print("== learn ==")
    spec = test_learn()
    print("== evaluate ==")
    test_evaluate(spec)
    print("== build ==")
    test_build(spec)
    print("== compose ==")
    test_compose(spec)
    print("== demo ==")
    test_demo()
    print(f"\n通过 {len(PASS)} 项，失败 {len(FAIL)} 项")
    for f in FAIL:
        print("  ✗", f)
    return 1 if FAIL else 0


if __name__ == "__main__":
    sys.exit(main())
