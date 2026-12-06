# agent-office — 内部契约 (CONTRACT)

> 三个 skill 并行开发必须遵守的接口。**改契约前先改这个文件。**

## 目录

```
agent-office/
  office.py                 # 唯一 CLI 入口（统一 argparse，子命令按 skill 分派）
  core/util.py              # 共享工具：颜色/文本/markdown大纲解析/SkillStore
  skills/excel/{api.py, ...}
  skills/ppt/{api.py, ...}
  skills/writing/{api.py, ...}
  skills_store/<kind>/<slug>.skill.json    # 学到的技能产物（kind ∈ excel|ppt|writing）
  examples/                                # 演示素材与产物
  tests/
```

约定：**每个 skill 只暴露一个 `api.py`**，CLI 只调 `api.py` 里的这几个函数。其余文件（parser/evaluator/render…）自由组织，但必须在 `api.py` 之下。

## 公共约束

- Python ≥ 3.10，只用已装好的三方库：`openpyxl`、`python-pptx`、`Pillow`、`numpy`。**不新增依赖**（不 pip install，不改 requirements）。
- 所有函数吃/吐纯 dict / 基本类型，**不返回自定义类实例**（便于序列化进 skill json）。
- 学到的技能一律写成 json：`SkillStore().save(kind, name, spec)`,读取 `SkillStore().load(kind, name)`。
- 失败要抛异常（`ValueError` 带中文提示），不要 `print` 后返回 None。CLI 会捕获并打印。
- 日志用 `print(..., file=sys.stderr)`，**stdout 保持干净**（CLI 可能输出 json）。
- 中文路径 / 中文文件名必须能跑。

---

## 1. excel skill — `skills/excel/api.py`

```python
def learn(xlsx_path: str, name: str, sheet: str | None = None,
          options: dict | None = None) -> dict:
    """解析一个 xlsx：识别输入维度、公式依赖、数字格式、样式，产出并保存 skill spec。"""

def evaluate(spec: dict, inputs: dict) -> dict:
    """纯 Python 求值：返回 {"outputs": {key: value}, "cells": {ref: value}, "logs": [...]}"""

def build(spec: dict, inputs: dict, out_path: str,
          options: dict | None = None) -> dict:
    """按 spec + 输入生成 xlsx，公式写进单元格（Excel 打开即可算），同时把求值结果写进相邻缓存/报告。"""

def compose(specs: list[dict], mapping: dict | str | None, out_path: str,
            pipeline_inputs: dict | None = None) -> dict:
    """多表核算组合：每个 spec 一个 sheet，按 mapping 把上游 outputs 接到下游 inputs。"""
```

### spec schema（存 `skills_store/excel/<slug>.skill.json`）

```jsonc
{
  "kind": "excel-calculation",
  "name": "sales-commission",
  "version": 1,
  "source": {"file": "...", "sheet": "Sheet1", "learned_at": "..."},
  "inputs": [{
      "key": "unit_price",          // 稳定 key（由 label/地址生成，snake_case）
      "label": "单价",
      "cell": "B2",                  // 该 sheet 内地址，可含 $ 与跨表 'Sheet1'!B2
      "dtype": "number|text|date|percent|currency|bool",
      "default": 0,
      "unit": "元",
      "range": "B2:B6",              // 若该输入是一维区域（批量行），给 range
      "required": true
  }],
  "outputs": [{"key": "total", "label": "合计", "cell": "B10", "dtype": "currency"}],
  "cells": [{                        // 全量单元格清单，构建时按此还原
      "ref": "B2", "role": "label|input|formula|const|output|header",
      "value": 12, "formula": "=B2*C2",
      "numfmt": "#,##0.00", "style": {"bold": true, "fill": "#DCE6F1", "align": "center"}
  }],
  "formulas": [{"ref": "B10", "formula": "=SUM(B2:B9)", "deps": ["B2", "B3"], "output": "total"}],
  "layout": {"rows": 12, "cols": 6, "merges": ["A1:F1"], "col_widths": {"A": 18}, "freeze": "B3"},
  "params": {"tax_rate": {"value": 0.13, "label": "税率", "numfmt": "0.00%"}},
  "notes": "识别到的说明文字"
}
```

要点：
- `inputs` 是**对外的输入维度**，CLI 的 `--in k=v` 只认这里；`params` 是全局常量（如税率），也可 `--param k=v` 覆盖。
- 公式**必须保留原始 Excel 语法**（`=SUM(...)`、`$B$2`、`'Sheet 2'!A1`）。
- 求值器需支持：四则/幂/百分号、比较、字符串拼接 `&`、括号、区域引用、跨表引用、命名区域；
  函数：`SUM AVERAGE MIN MAX ROUND ROUNDUP ROUNDDOWN ABS IF AND OR NOT IFERROR SUMIF SUMIFS COUNT COUNTA COUNTIF AVERAGEIF SUMPRODUCT VLOOKUP INDEX MATCH LEN LEFT RIGHT MID CONCAT CONCATENATE TEXT TODAY YEAR MONTH DAY PMT FV PV NPV IRR MAXIFS/MINIFS`（能实现多少实现多少，未实现的函数在 `evaluate` 的 `logs` 里报 `unsupported:FN` 并返回 `#NAME?`，但 `build` 仍要写出正确公式）。
- `build` 必须让**生成的 xlsx 与原始表在结构和格式上可辨认为同一模板**：合并、列宽、行高、数字格式、字体、填充、边框、冻结、sheet 名都要还原。

### compose mapping
```jsonc
{"links": [{"from": "skillA.total", "to": "skillB.revenue"}]}
```
也接受字符串形式 `"a.total->b.revenue, a.tax->b.tax"`。执行顺序按依赖拓扑排序；没有依赖的按传入顺序。

---

## 2. ppt skill — `skills/ppt/api.py`

```python
def learn(source_path: str, name: str, options: dict | None = None) -> dict:
    """.pptx → 抽取配色/字体/版式/装饰；.png|.jpg → 抽配色 + 布局原型。产出并保存 spec。"""

def build(spec: dict, outline_md_or_dict, out_path: str,
          options: dict | None = None) -> dict:
    """把文本大纲渲染成 pptx。返回 {"slides": n, "layouts_used": [...], "warnings": [...]}"""

def outline(text: str, title: str | None = None) -> dict:
    """文本 → 大纲 dict（调 core.util.parse_outline，可加 LLM 兜底）。"""
```

### spec schema（`skills_store/ppt/<slug>.skill.json`）

```jsonc
{
  "kind": "ppt-style",
  "name": "camera-<slug>",
  "canvas": {"width_in": 13.333, "height_in": 7.5},
  "palette": {"bg": "#0B1020", "surface": "#151B2E", "fg": "#FFFFFF",
              "muted": "#9AA4B2", "accent": "#3DDC97", "accent2": "#FF6B6B"},
  "fonts": {
    "title":    {"family": "PingFang SC", "size": 40, "bold": true,  "color": "#FFFFFF"},
    "subtitle": {"family": "PingFang SC", "size": 20, "bold": false, "color": "#9AA4B2"},
    "body":     {"family": "PingFang SC", "size": 16, "bold": false, "color": "#E6EBF2"},
    "caption":  {"family": "PingFang SC", "size": 11, "bold": false, "color": "#9AA4B2"}
  },
  "layouts": [                        // role ∈ cover|section|content|bullets|data|quote|end
    {"role": "cover", "boxes": [
        {"kind": "text", "slot": "title", "x": 0.9, "y": 2.3, "w": 8.4, "h": 1.5,
         "font": "title", "align": "left", "anchor": "mid", "max_lines": 2},
        {"kind": "rect", "x": 0.9, "y": 1.9, "w": 1.2, "h": 0.09, "fill": "#3DDC97"},
        {"kind": "line", "x1": 0, "y1": 7.2, "x2": 13.33, "y2": 7.2, "color": "#232C42", "width": 1}
    ]}
  ],
  "decor": {"style": "geo|band|none", "ops": [...]},   // 可自由定义，build 需消费
  "bullet": {"char": "•", "indent_in": 0.28, "space_after_pt": 8},
  "table": {"header_fill": "#3DDC97", "header_fg": "#0B1020", "border": "#2A3550", "row_fill": "#151B2E"},
  "footer": {"text": "© {year} {company}", "show_page_number": true}
}
```

坐标一律**英寸 (float)**，原点左上。`slot` 取值集合固定：
`title, subtitle, body, bullets, kpi, kpi_label, image, table, quote, source, footer, page_no, logo`。
`build` 必须在**缺 slot 时优雅降级**（例如 content 版式没有 kpi 就跳过），并在 `warnings` 里说明。

单元格内文字自适应：超框自动缩字号（最低 10pt）、超行数截断加省略号，不溢出。

---

## 3. writing skill — `skills/writing/api.py`

```python
def learn(sample_paths: list[str], name: str, options: dict | None = None) -> dict:
    """少样本解析：文体类型、结构骨架、语气、句长分布、词库、排版规则。产出并保存 spec。"""

def generate(spec: dict, topic: str, brief: dict | None = None,
             options: dict | None = None) -> str:
    """按主题 + 风格生成 Markdown 文案。brief 可含 {"keywords":[], "audience":"",
    "points":[], "cta":"", "word_count":800, "title":""}"""

def critique(spec: dict, text: str) -> dict:
    """风格一致性打分：{"score": 0-100, "dims": {...}, "issues": [...]}"""
```

### spec schema（`skills_store/writing/<slug>.skill.json`）

```jsonc
{
  "kind": "copy-style",
  "name": "brand-wechat",
  "doc_type": "公众号推文|产品文案|行业分析|小红书笔记|新闻稿|方案|通用",
  "n_samples": 5,
  "samples": [{"file": "...", "chars": 1200, "fingerprint": "..."}],
  "structure": {
    "pattern": "标题→引子→痛点→方案→证据→行动",
    "sections": [{"role": "hook", "name": "引子", "sentences": 2, "ratio": 0.10,
                  "sample_headings": ["..."]}]
  },
  "tone": {"person": "第二人称", "formality": 0.45, "energy": 0.6,
           "emotional_words": ["...", "..."], "banned_words": ["..."],
           "signature_phrases": ["..."]},
  "sentence": {"avg_units": 32, "p90_units": 52, "question_rate": 0.08,
               "exclaim_rate": 0.02, "first_word_openers": ["..."]},
  "lexicon": {"openers": [], "transitions": [], "emphasis": [], "closers": [], "cta": []},
  "format": {"heading_style": "## 一、{title}", "list_style": "- ", "emoji": "none|light|heavy",
             "para_max_sentences": 3, "use_bold_lead": true},
  "few_shot": ["最像的2-3段原文摘录，供 LLM provider 使用"]
}
```

生成策略：
1. **确定性引擎（默认，离线可用）**：从 spec 的句型骨架 + 词库里组句，按 `structure.sections` 的 ratio 分配字数，套用 `format`。必须读起来像人话，不许出现「占位符」「XXX」「[待填]」。
2. **LLM 增强（可选）**：存在环境变量 `OPENAI_API_KEY`（+ 可选 `OPENAI_BASE_URL`、`OFFICE_LLM_MODEL`）时，用 `core/llm.py` 的 `chat()` 把 `few_shot` + spec 摘要作为系统提示，让模型写。失败静默回退到 1。
3. `critique` 用同一个分析器算距离，能对比「原文 vs 仿写」，两个方向都要跑通。

---

## CLI（office.py）

```
office.py skill list [--kind excel|ppt|writing]
office.py excel learn <file.xlsx> --name N [--sheet S]
office.py excel eval  --skill N [--in k=v ...] [--param k=v ...]
office.py excel build --skill N [--in k=v ...] [--param k=v ...] -o out.xlsx
office.py excel compose --skills a,b --map "a.total->b.revenue" [--in skill.k=v] -o out.xlsx
office.py ppt learn <file> --name N
office.py ppt build --theme N --outline file.md -o out.pptx [--title T]
office.py write learn <samples...> --name N [--type 公众号推文]
office.py write gen --style N --topic "..." [--brief f.md|f.json] [--words 800] -o out.md
office.py write score --style N --file out.md
office.py demo            # 三个 skill 端到端跑一遍，产物落 examples/
```

退出码：成功 0，参数/文件错误 2，内部错误 1。

## 测试

`tests/test_<skill>.py`，用 `python3 -m pytest -q` 或 `python3 tests/run_all.py` 都能跑。
每个 skill 至少覆盖：learn→spec 关键字段；build/eval 数值正确（含一处手算校验）；异常路径。
