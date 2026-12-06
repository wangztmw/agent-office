# agent-office

[![repo](https://img.shields.io/badge/github-wangztmw%2Fagent--office-181717)](https://github.com/wangztmw/agent-office)

> 三个"会干活"的办公技能：**把 Excel 的核算逻辑学成技能**、**把 PPT 的视觉风格拍成模板**、**把文案的写作风格学成样本库**。
> 输入换成数据 / 主题 / 文本，输出直接是能交差的工作簿、演示文稿、成稿。

```
office.py excel learn  →  技能(json)  →  office.py excel build  ←  输入参数
office.py ppt   learn  →  模板(json)  →  office.py ppt   build  ←  文本大纲
office.py write learn  →  风格库(json) →  office.py write gen    ←  主题
```

---

## 快速开始

```bash
cd agent-office
python3 office.py demo          # 一条命令跑通全部三个技能 + 一次跨技能串联
python3 tests/run_all.py        # 跑测试
```

单技能用法：

```bash
# 1) Excel：解析一张真实核算表的逻辑与格式，学成技能
python3 office.py excel learn examples/excel/sales_commission.xlsx --name sales
python3 office.py skill list --kind excel        # 看学到哪些输入维度

#    换一套输入，直接长出新的核算表（公式是活的，Excel 打开即算）
python3 office.py excel eval  --skill sales --in unit_price=120 --in quantity=8
python3 office.py excel build --skill sales --in unit_price=120 --in quantity=8 -o 报价单.xlsx

#    多个核算逻辑组合成一条流水线（上游输出 → 下游输入）
python3 office.py excel compose --skills sales,budget \
        --map "sales.total->budget.revenue" -o 经营测算.xlsx

# 2) 相机 PPT：拍下一份 PPT（或一张幻灯片截图），把风格变成模板
python3 office.py ppt learn examples/ppt/source_dark.pptx --name dark-green
python3 office.py ppt learn examples/ppt/source_light.png  --name magazine-light
python3 office.py ppt build --theme dark-green --outline examples/ppt/brief_demo.md -o 汇报.pptx

# 3) 写作系统：6 篇样本学出风格，换个主题重写
python3 office.py write learn examples/writing/samples/0*.md --name b2b-saas
python3 office.py write gen --style b2b-saas --topic "企业如何把 AI Agent 落进日常流程" -o 推文.md
python3 office.py write score --style b2b-saas --file 推文.md     # 风格一致度打分
```

---

## 三个技能各自解决什么

### ① `excel` — 核算技能（解析逻辑 → 从输入重建）

**不是"复制表格"，是"把表格拆成公式 + 输入维度 + 格式"再重新长出来。**

| 阶段 | 做的事 |
|---|---|
| `learn` | 用 openpyxl 双遍读取（`data_only=False` 取公式，`data_only=True` 取缓存值）。识别：无公式却被引用的 → **输入维度**；叶子公式 → **输出**；公式字符串原样保留 + 解析 A1/区域/跨表/绝对引用依赖；合并、列宽、行高、数字格式、字体、填充、边框、冻结全部入册 |
| `evaluate` | 自带**公式求值器**（tokenizer → AST → 拓扑序求值），40+ 函数，支持区域广播、错误值传播。不装 Excel 也能算出结果 |
| `build` | 按 spec 重建工作簿：输入写值、公式写公式（Excel 打开自动算）、格式还原。生成结果与源表结构可辨认为同一模板 |
| `compose` | 多技能 → 多 sheet，按 `from->to` 连边、拓扑排序、上游输出喂下游输入，可选写成跨表引用公式（真联动） |

价值点：拿到别人的测算表，**不用问逻辑**——学一次，之后只给数字。

### ② `ppt` — 相机 PPT（拍风格 → 变成模板）

| 输入 | 学到什么 |
|---|---|
| `.pptx` | 按面积/频次加权抽配色 → 定角色（bg/surface/fg/muted/accent）；按位置与字号聚类定字体层级；按几何+内容给每页分角色（cover/section/content/data/quote/end），把**真实 shape 的坐标、填充、圆角、线条克隆成 layout**；装饰元素入册 |
| `.png/.jpg` | numpy 手写 k-means 取主色，按饱和度×面积定 accent，亮度判明暗主题并保证对比度 ≥ 4.5；行/列投影找标题带与留白边距，匹配 4 种版式原型（centered-hero / left-editorial / split / banded） |

`build` 侧：Markdown 大纲（`# 标题` / `## 一页` / `- 要点` / `:指标: 数字` / 表格 / `>` 引言）→ 全套页面。
文字自适应：CJK 按 2 单位估算宽度 → 超框二分降字号（最低 10pt）→ 仍超则截断加省略号，**不溢出、不重叠**。
表格是真表格（斑马纹 + 主题表头），KPI 是网格排版，备注写进 speaker notes。

价值点：**模板不是选一个内置主题，是从你现有的 deck 里长出来的。**

### ③ `writing` — 写作系统（少样本 → 风格库 → 重写）

`learn` 对每个样本量化出：

- **文体判定**（公众号推文 / 产品文案 / 行业分析 / 小红书 / 新闻稿 / 方案）— emoji、小标题、CTA 词、数据引用、人称等信号加权
- **结构骨架** — 分块 + role 打标（hook/context/pain/solution/proof/cta/close）→ 得到 `标题→引子→痛点→方案→证据→行动` 这种 pattern，附各段字数占比
- **语气** — 人称、正式度、能量、情感词、signature phrases（跨样本重复 ≥2 次的短语，这是"风格指纹"）
- **句式分布** — 平均/90 分位句长、疑问率、感叹率、句首词习惯
- **格式规则** — 小标题写法、列表符、emoji 强度、段落句数上限

`generate` 两条路径：**离线确定性引擎**（句式骨架库 + 槽位填充 + 衔接词 + 按占比分配字数）保证开箱可用；
检测到 `OPENAI_API_KEY` 时走 **LLM 增强**（few-shot 原文进 system prompt），失败静默回退。
`critique` 用同一套分析器把成稿和经验画像逐维对比，给出 0-100 分和可执行的中文修改建议。

价值点：**同一主题，换个人设就是另一种字。** 且能解释"为什么像 / 不像"。

---

## 架构

```
office.py                  CLI：唯一入口，argparse 子命令，懒加载各 skill
core/util.py               颜色运算 / 文本度量 / Markdown 大纲解析 / SkillStore
core/llm.py                可选 LLM 桥（stdlib urllib，无 key 则全程离线）
skills/excel/api.py        learn / evaluate / build / compose
skills/excel/formula.py    公式 tokenizer + AST + 求值器
skills/ppt/api.py          learn / build / outline
skills/ppt/learn_pptx.py   deck → 风格 spec（含 shape 克隆）
skills/ppt/learn_image.py  截图 → 配色 + 版式原型
skills/ppt/render.py       版式 spec + 大纲 → pptx（自适应排版）
skills/writing/api.py      learn / generate / critique
skills/writing/analyze.py  样本 → 风格指纹
skills/writing/generate.py 风格指纹 + 主题 → 文案
skills_store/<kind>/*.skill.json   学到的技能（纯 JSON，可版本管理、可手改、可分享）
examples/                  演示素材与产物
```

**设计约束**（写在 `CONTRACT.md`）：技能产物一律纯 JSON、坐标一律英寸、函数只吃吐 dict、只依赖 openpyxl / python-pptx / Pillow / numpy。
换句话说：**技能是数据，不是代码**——学会的 excel/ppt/写作技能可以直接放进 git、发给同事、被别的程序读。

---

## 跨技能串联

`office.py demo` 的最后一步：把写作技能产出的公众号文案，用大纲解析切成页面，再用两个"拍来的"PPT 模板各渲染一份 deck。
这就是 agent-office 的意思——**技能之间能接起来，一条链走完从文字到交付物。**

---

## 实测结果

| 项 | 结果 |
|---|---|
| `excel learn` 一张销售提成表 | 识别 5 个输入维度 / 3 个输出 / 11 条公式 / 2 处合并，列宽、数字格式、填充、加粗全部还原 |
| `excel build` 保真度 | 重开生成文件逐项比对：合并区、列宽、`¥#,##0.00`、`0.00%`、公式字符串、填充色**全部一致** |
| `excel compose` 双表联动 | `sales.total=4862.62` → `budget.revenue`，两 sheet 拓扑排序写出 |
| `ppt learn` 从 pptx 拍 | 精确命中源 deck 配色 `#0B1020 / #FFFFFF / #3DDC97`，克隆出 cover/content/data/end 版式 |
| `ppt learn` 从 png 拍 | 命中 `#F6F1E7 / #14213D / #E56E51`，自动判为 `split` 原型 |
| `ppt build` 生成质量 | 7 页，warnings=0，**文字重叠 0、越界 0、溢出 0**；KPI 网格、真表格、页码、备注齐备 |
| `write learn` 6 篇样本 | 归纳出 `标题→引子→方案→方案→行动`、正式度 0.655、均句长 57.8、signature phrases |
| `write gen` 风格重写 | 916 字，自评 **91.2** 分；换成小红书风格打同一篇只剩 **51.8** 分（区分度 39） |
| 测试 | **106 + 32 + N 断言全绿**，`python3 tests/run_all.py` 一键跑 |

测试通过 `OFFICE_STORE` 环境变量把技能库指向临时目录，不会污染 `skills_store/`。

---

## 已知边界

- `evaluate` 的公式求值器覆盖 40+ 常用函数；遇到未实现的函数会在 `logs` 记 `unsupported:FN` 并返回 `#NAME?`，但 `build` 写出的仍是**原始公式**，Excel 打开照样能算。
- `compose` 默认把上游输出写成常量值；需要真联动时传 `options={"link_mode": "formula"}` 写成 `='Sheet'!B10` 跨表引用。
- 写作技能的确定性引擎离线和在线都可用；设 `OPENAI_API_KEY` 后自动走 LLM 增强，失败静默回退。
- PPT 文字自适应基于字符宽度估算（CJK=2 单位），极细长段落仍可能被截断——但会记 warning，不会静默溢出。
- `demo` 会重新生成 `examples/` 下的工作簿 / 演示文稿，二进制产物因此每次跑都会在 `git status` 里显示改动（zip 内部时间戳不同，内容等价）。想保持工作区干净就别把 `examples/` 当成源码来审。
- 技能 json 里的来源路径用 `core.util.rel_path()` 存成仓库内相对路径——仓库可移植，也不会泄露本机绝对路径；仓库外的样本仍记绝对路径。


