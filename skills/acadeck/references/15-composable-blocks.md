> **2026-12-06 修订**：本章原以 `compose_page.py`（写规格 → 解算坐标 → 编译整页）为主路径，
> 已废弃。现在只保留**版式参考**部分：网格、锚点、密度、块组合的思路。
> 建页一律走 `page_session.py`，坐标由**锚点**推出（`--below/--right-of/--align`），
> 不要再写 `page.json` 让脚本算坐标。

# S6 之一·可拼接积木（页面丰富度的来源）

> **核心判断：克制的是颜色，不是版式。**
> 参考件全篇只有一个强调色 `C00000`，但它的 52 页里有 9 类完全不同的骨架：巨号数字、图卡、推导、拼贴、双栏、三线表、引语带……
> **丰富感来自元素的组装拼接，不来自加颜色。** 这就是本文件存在的理由。

---

## 1. 为什么需要积木，而不是"每页一个模板"

两种做法都错：

| 做法 | 后果 |
|---|---|
| 每页一个整版模板 | 页数一多就僵；改一处要改 N 个模板；实际是"套模板"，不是"做设计" |
| 每页自由发挥 | 每页都从零摆，锚线漂移、字号乱、结构撞车，最后像拼贴垃圾 |

正确做法是**中间层**：一套固定网格 + 一套小积木（block），每页由 2~5 个积木组装。

- 网格和样式（字号、颜色）**全篇锁死** → 保证"一致"
- 积木组合**每页不同** → 保证"丰富"
- 积木是数据（`data/blocks.json`），不是模板文件 → 可 diff、可校验、可增删

---

## 2. 网格（所有积木的坐标系）

| 项 | 值 |
|---|---|
| 画布 | 960 × 540 pt（16:9） |
| 边距 | 左/右/下 **36 pt**，上 **30 pt**（参考件的标题就是更贴顶） |
| 列 | 12 列，列宽 63 pt，列间距 12 pt |
| 内容区 | x 36~924，y 30~504 |
| **text 区** | 第 3~9 列（x ≈ 261~699），对齐参考件的正文列 |
| **bleed 区** | 允许图片出血到画布边缘 |

**硬规则**：文字积木一律落在 text 区；只有 `figure-hero` / `figure-callouts` / `collage-grid` 允许出血。

---

## 3. 积木目录（16 个）

组合思路仍然有用：先用 `page_session.py query` 看当前页已有元素，再按锚点摆放（`--below/--right-of`）。

### 3.1 骨架类（chrome）
| id | 名称 | 页内高度 | 关键约束 |
|---|---|---|---|
| `title-rail` | 标题锚线 | 65 pt | 标题 ≤18 字；配一条 1pt 细线 |
| `section-numeral` | 巨号章节页 | 400 pt | 180pt 数字 + 40pt 章名，**全页只有两个元素** |
| `agenda-list` | 目录条目 | 300 pt | 2~5 条，44pt 序号 + 28pt 章名 |

### 3.2 文字类（text）
| id | 名称 | 页内高度 | 关键约束 |
|---|---|---|---|
| `claim-line` | 一句话主张 | 34 pt | ≤28 字；全篇信息密度基准（10 秒可读） |
| `body-paragraph` | 正文段 | 110 pt | ≤3 行、每行 ≤21 字；**超过就拆页** |

### 3.3 强调类（emphasis）——**每页最多 1 个**
| id | 名称 | 页内高度 | 关键约束 |
|---|---|---|---|
| `hero-number` | 巨号数字 | 210 pt | 数字 ≤4 字符 + 一句解释 |
| `quote-band` | 引语带 | 120 pt | ≤40 字；配来源行 |

### 3.4 媒体类（media）
| id | 名称 | 页内高度 | 关键约束 |
|---|---|---|---|
| `figure-hero` | 整幅图卡 | 300 pt | 图 ≥60% 页宽；图注在下 |
| `figure-callouts` | 图 + 引线标注 | 300 pt | 2~3 条标注，图占 72% 宽 |
| `collage-grid` | 拼贴网格 | 300 pt | 4~9 张等距小图 |

### 3.5 数据类（data）
| id | 名称 | 页内高度 | 关键约束 |
|---|---|---|---|
| `kpi-row` | 并排指标 | 150 pt | 2~4 个；44pt 数字 + 标签 |
| `three-line-table` | 三线表 | 220 pt | ≤6 行 5 列；只留顶/表头/底线 |

### 3.6 结构类（structure）
| id | 名称 | 页内高度 | 关键约束 |
|---|---|---|---|
| `two-col-compare` | 双栏对比 | 285 pt | 两侧**必须同构**；中间一条 1pt 竖线 |
| `process-steps` | 流程步骤 | 150 pt | 3~4 步，编号 + 基线；**不用框+箭头** |

### 3.7 公式类（math）
| id | 名称 | 页内高度 | 关键约束 |
|---|---|---|---|
| `equation-brace` | 大括号公式组 | 220 pt | 2~4 条命名公式，用于理论总览 |
| `equation-single` | 单条推导式 | 120 pt | 推导页主力，配合 Morph 逐条累加 |

---

## 4. 组装纪律（`page_session.py check` 会检查）

| # | 规则 | 违反后果 |
|---|---|---|
| 1 | 单页积木 ≤ **5** | 超过说明该拆成两个物理页（用 Morph 连） |
| 2 | `emphasis` 类每页 ≤ **1** | 两处都强调 = 没有重点 |
| 3 | 每页至少一个 media/data/math | 连续纯文字页观众会睡 |
| 4 | 相邻两页骨架不得相同（family 序列不连续三次） | 这就是"每页给人多样性"的可检验指标 |
| 5 | 文字不进 margin，不出血；媒体可出血 | 出血的文字会被投影切掉 |
| 6 | 样式只在 `styles` 里改，实例上不许改字号/颜色 | 一页一个字号 = 廉价感 |
| 7 | 文字积木之间重叠 ≥15% 即为错 | 视觉上会糊在一起 |

规则 4 需要跨页信息，`page_session.py check` 只做单页校验；跨页由 S7 审核检查（`08-review-visual.md` R6）。

---

## 5. 怎么用

```bash
# 1) 看某个组合解算出什么坐标
python scripts/compose_page.py --spec assets/page-specs/p6-kpi.json --plan

# 2) 校验这个组合合不合规
python scripts/compose_page.py --spec assets/page-specs/p6-kpi.json --verify

# 3) 直接把文字/线/色块画进已有 deck 的第 N 页
python scripts/compose_page.py --spec ... --draw --deck work/deck.pptx --slide 7 \
       --tokens data/theme.example.json
```

页面规格（`page-specs/*.json`）只写"用哪些积木、每块说什么"，不写坐标：

```json
{
  "page": 6, "gap_pt": 16,
  "blocks": [
    {"id": "title-rail", "col": 3, "span": 6, "content": {"title": "主要结果"}},
    {"id": "kpi-row", "col": 3, "span": 6, "y": 118, "height_pt": 150,
     "content": {"kpis": [{"value": "3.2×", "label": "分辨率提升"}, ...]}},
    {"id": "claim-line", "col": 3, "span": 6, "y": 440, "content": {"claim": "代价远小于收益"}}
  ]
}
```

**先分清两层**：几何解算（本文件，按 12 栏算坐标）与**操作**（`ops.py`，一次做一件事）。
积木给出"这块区域在哪"，操作负责"往这块区域里放什么"。两者组合使用。

`compose_page.py` 负责：列 → 绝对坐标、列表槽位展开（`kpis`/`items`/`steps`/`callouts` 各展开成 N 组文字）、边距与重叠校验。

**`--draw` 的适用范围**：它每次自己 `open/save/关`，适合**单页补画**。整份构建（要一次会话连画十几页）请 `from compose_page import resolve`，自己持有一个 driver 会话画完——否则每页都开关一次 PowerPoint，慢且容易撞上"绑定到正在退出的实例"。

**未完成的槽位**（`figure` / `table` / `equations` / `tiles`）会被标成 `pending` 并打印尺寸——它们需要图片、表格对象或 OMML，由 S5 与 `inject_omml.py` 补。

**`three-line-table` 已支持文字原语**：给 `content.table` 传 `headers` / `rows`（可选 `col_weights`），
`resolve()` 会展开成**每格一个可编辑文本框 + 三条线**（顶线 1.5pt、表头下 1.0pt、底线 1.5pt）。

```json
{"id":"three-line-table","slot":"table","col":1,"row":1,"span":12,
 "content":{"table":{
   "headers":["工况","W（实测）","现象","结论"],
   "rows":[["极低速","待测","轮组停转","判据成立"]],
   "col_weights":[2,2,3,2]}}}
```

不给 `headers/rows` 时仍标 `pending`。**注意**：这是文本框拼的三线表，不是 PowerPoint 表格对象——
好处是不带默认样式、对齐完全受控；代价是不能像表格那样合并单元格。

---

## 6. 每页一个骨架：怎么排才"丰富"而不是"花"

**参考件的做法**（逆向自 §3 的 9 类版式，见 `docs/reference-deck-analysis.md`）：连续几页讲同一件事时，骨架按"**先总览、再拆解、再并置、最后收束**"轮换：

```
推导章（10 页）：
  总览（equation-brace，一页列三根支柱）
  → 拆解（equation-single，一页一条）
  → 拆解 + 图（figure-callouts）
  → 并置（collage-grid 或 two-col-compare）
  → 收束（claim-line + hero-number）
```

**硬规则**：一个逻辑页内部（多张物理页）**至少换两次骨架**。连续三张同一骨架 = S7 判"单调"。

---

## 7. 与其它文件的关系

| 文件 | 关系 |
|---|---|
| `05-pagination-and-motion.md` | 决定"一页拆几张"；本文件决定"每张长什么样" |
| `07-elements-and-continuity.md` | 提供元素替代表与硬参数；本文件提供可组装的成品骨架 |
| `data/blocks.json` | 积木定义（机器读） |
| `assets/page-specs/*.json` | 三个可直接跑的例子（装置页 / 双栏 / 指标） |
| `data/theme.example.json` | `--draw` 用的最小主题（hex + 字体） |
| `09-language-polish.md` | 收官时的渐变/表格高级处理 |
