# 操作目录：不要手摆形状，先查这里

> **给执行 agent 的话**：画页面之前先读这一页。下面每个"操作"都是一个 Python 函数，
> 一次调用完成一件事（命名、默认样式、几何关系都已处理）。
> 手写 5~10 个 COM 调用去拼同一个东西，既慢又容易不一致。
>
> 查目录：`python scripts/ops.py --list`；
> 看单个：`python scripts/ops.py --describe picture_in_shape`。

---

## 0. 为什么要有这一层

视频教程讲的是**操作**（"把图片放进形状里"、"给这条线换成红色轮廓"），不是 COM 调用。
如果每个页面都从 `slide.Shapes.AddShape(...)` 开始写，会出现三个问题：

1. 命名不一致（有人写 `!!k-wheel`，有人写 `!!k-obj7`），Morph 配对就断；
2. 默认值散落各处（同一个色号抄错一次就串色）；
3. 新 agent 不知道有哪些"标准做法"，只能重新发明。

`ops.py` 把这些收成 9 个动词。**能用动词解决的，不要落回原语。**

---

## 1. 目录

| 操作 | 什么时候用 | 不要用在 |
|---|---|---|
| `picture_in_shape` | 图片要**跟着版式走**（推镜、放大、跨页延续） | 只是静态摆一张图（直接 `AddPicture`） |
| `callout` | 标签要指向图上**某个具体部件**（≤4 处） | 图上部件超过 4 个（改用 `legend`） |
| `three_line_table` | 任何多行表格；要合并单元格时**必须**用它 | 只是两三个数字（用 `kpi_row`） |
| `kpi_row` | 2~3 个头条数字 | 数字之间没有可比性（那就写成正文） |
| `legend` | 图上 **4 个以上**带标注的部件 | 部件少、位置又分散（`callout` 更直接） |
| `image_strip` | 图片轮播/胶卷（纵向排图 + 当前张置顶上移） | **学术汇报少用**：一组结果更适合并排小图，不是轮播 |
| `reveal_list` | 多段列表逐条出现（**默认行为**，此操作使其显式） | 单段文本（会报错，用 `add_effect`） |
| `emphasis_numbers` | 数字换衬线罗马体 + 加粗 ×1.12 + 细空格，与中文分开 | 数字很多、要当表格用时 |
| `fit_text` | 每页文字定稿后缩框（单行才收宽度，**只收不涨**） | 多行段落要保宽；开着 AutoSize 时 BoundHeight 是自指的，别量 |
| `deco_band` | 边缘半透明竖带（≤15%），给页面一个"地" | 已有大图占满的页 |
| `title_rule` | 标题旁短线 | 标题已经很长、不需要再加线 |
| `subtitle_block` | 副标题旁小色块 | 副标题与正文已靠字号区分 |
| `native_chart`（操作） | 原生图表（散点/折线/柱），**不依赖 Excel**；内部关掉数据工作簿 | 只是"示意"、数据不外露（用 `bar_row`） |
| `axes_box` | 任何坐标框：先出框和刻度，再让数据长出来 | 只有一根基线（用 `baseline`） |
| `polyline` | 折线/趋势线/力路（一个对象的整条线） | 只需要一段直线（用 `axis_line`） |
| `equation` | 原生公式（真 Word 建式→剪贴板→粘贴） | 批量注入用 `inject_omml` |
| `text_formula` | OMML 不可信时的公式（富文本真上下标） | 需要可搜索/可编辑数学（用 OMML） |
| `bar_row` + `reveal_bars` | 一小组数据要"长出来"（结果页） | 数据多于 ~8 组（该用真图表） |
| `baseline` | **任何**装置/光路/机构图的底座 | 纯文字页 |
| `axis_line` | 光轴、中心线、运动路径；虚线=计划中的路径 | 装饰性横线（用 `deco-` 形状） |
| `outline_state` | 用轮廓标记状态：选中 / 告警 / 达标 | 纯装饰强调（那是 accent 色的事） |
| `shape_step` | 同一个**东西**在两页之间变形（同名、不同预设） | 装饰性地"圆变方"（观众会问为什么） |
| `tag_morph` | 声明"这个对象延续到下一页" | 只在一页出现的对象 |

---

## 2. 用法示例

### 2.1 图片要跟着推镜

```python
from ops import picture_in_shape, tag_morph

rig = picture_in_shape(drv, slide, "!!k-rig", (120, 120, 480, 300), "rig.png", line=G)
# 下一页：同名，换 bbox（放大 + 平移），图片会跟着容器一起推
```

**为什么不是 `AddPicture`**：独立图片没有容器，Morph 只能让它整张淡出淡入；
装进形状后，容器形变时图片跟着变。

### 2.2 装置图（底座 + 轴线 + 图例）

```python
from ops import baseline, axis_line, legend

baseline(drv, slide, "#s4-rail", (70, 452, 660, 6))
axis_line(drv, slide, "#s4-axis", (118, 140), (520, 140), dashed=True)
legend(drv, slide, "#s4-legend", (650, 150, 290, 300), [
    ("圆盘", "被预压夹持，绕 O 旋转"),
    ("驱动轮", "顶住盘缘，靠摩擦传力"),
])
```

**判据**：先有 `baseline` 和 `axis_line`，再放零件。缺这两条，零件再精致也像素材堆。

### 2.3 三线表

```python
from ops import three_line_table
three_line_table(drv, slide, "#s5-table", (36, 132, 648, 190), [
    ["工况", "轮速 W", "观测现象", "判据"],
    ["极低速", "待测", "轮组停转", "预压不足"],
], cn_font="微软雅黑", en_font="Arial", rgb=0x1B1B1B)
```

### 2.4 头条数字

```python
from ops import kpi_row
kpi_row(drv, slide, "#s8-kpi", (36, 150, 648, 140), [
    ("≤10%", "重复性", "同工况 5 次极差"),
    ("≤0.1 mm", "同轴度", "盘心与轮心"),
    ("≤20 ms", "延时", "指令到动作"),
])
```

### 2.5 同一个东西变形

```python
from ops import shape_step
a = shape_step(drv, s1, "!!k-drop", (300, 200, 160, 160), kind=9, fill=G)   # 圆
b = shape_step(drv, s2, "!!k-drop", (520, 300, 220, 120), kind=1, fill=G)   # 方
```

**实测**（`docs/05e-morph-capability.md`）：同名时**不同预设也会插值几何**——
圆→方出现真实的中间形态，面积比与 1/(π/4) 吻合到 0.5%。
教程说"只能是同一个形状"：普通用户拿不到同名；本技能有名字控制权。

### 2.6 柱状图逐根生长（结果页）

```python
from ops import bar_row, reveal_bars
r = bar_row(drv, slide, "#s7-chart", (80, 120, 700, 260),
            [("极低速", 2, 10), ("次低速", 6, 10), ("较高", 9, 10)])
reveal_bars(drv, slide, r["bars"])       # 每根从基线向上擦入，after previous
```

**为什么不用真图表对象**：图表对象自带主题样式（要压很久），而且**每根柱子无法单独动**；
形状搭的柱可以逐根 `wipe(up)`，读作"数据在长"。

实测映射（`add_effect(..., effect=22, direction=...)`）：**1=上 / 2=右 / 3=下 / 4=左**。

### 2.7 列表逐条出现（实测：本来就是默认）

```python
from ops import reveal_list
reveal_list(drv, slide, textbox)      # 3 段以上才允许；单段会 ValueError
```

**实测**：给**多段**文本框加进入效果，PowerPoint 自动写出 `<p:bldP spid=.. grpId=..>`，
即**按段落逐条 build**——不需要额外开关。`TextUnitEffect` 0/1/2 都能设，
但 XML 里没有可见差异，说明粒度就是默认的"按段落"。

所以 07 手册那条"列表逐条出现"是**天然满足**的；这个操作的用途是：
① 明确意图；② 设 after previous；③ 单段时拒绝（避免把普通形状效果说成列表动画）。

### 2.7b 原生图表：不关数据工作簿，就只能建第一张

```python
from ops import native_chart

native_chart(drv, slide, "#s18-chart", (72, 122, 520, 300), kind=-4169,
             values=(1.0, 3.0, 6.0, 11.0), categories=(0.1, 0.2, 0.3, 0.4))
```

**实测**（2026-12-02）：同一 PowerPoint 进程里 `Shapes.AddChart2` **只有第一次成功**，
第二次起一律 `0x80020009 DISP_E_EXCEPTION`，而且报错信息只说"图表数据无法打开"，
看不出是上一张图挡住了。原因是上一张图的数据工作簿（"Microsoft PowerPoint 中的图表"）
仍然开着。本操作在建完图后调 `Chart.ChartData.Workbook.Close()`，第二张就能建。

`kind`：`-4169` 散点 / `57` 折线 / `51` 柱 / `4` 面积。数值经 `SeriesCollection`
写入，不需要本机装 Excel。多序列需要 `SeriesCollection.Add(ChartGroupIndex)` 的参数，
**实测未通过**，所以本操作只写单序列；要多条曲线请把理论曲线画成图片叠在图表上。

### 2.8 状态标记（Morph 会插值）

```python
from ops import outline_state
outline_state(drv, slide, wheel, 0xC00000, weight=3.0)   # 下一页同名，轮廓会平滑变红
```

---

## 3. 命名由操作代管

每个操作都按 `02-naming-and-conventions.md` 自动命名：

| 操作 | 产出名字 |
|---|---|
| `callout` | `<name>-leader`、`<name>-cap` |
| `kpi_row` | `<name>-0`、`<name>-0-label`、`<name>-0-unit` |
| `legend` | `<name>-0`、`<name>-0-cap` |
| `tag_morph` | 自动补 `!!k-` 前缀 |

**因此调用时必须给 `name`**，并且自己带上正确前缀（`!!k-` / `#sN-` / `deco-`）。
`-cap` 后缀有实际作用：字号校验会把它当"细排"而不是正文。

---

## 4. 操作不够用时怎么办

1. 先看 `--list` 里有没有能组合的（例如 `baseline` + `axis_line` + `picture_in_shape` 就是一张装置页）；
2. 真的缺，可以先用 `ppt_driver` 原语在**你自己的构建脚本**里实现，但必须
   **给新操作起名 + 写进本文件 + 加测试**（否则下一个 agent 看不见，也不会有回归保护）；
   只写在某个构建脚本里，下一个 agent 就看不见它。
3. 新增操作的最低要求：一条 trigger（什么时候用）、一条反例（什么时候别用）、一个 COM 测试。

---

## 5. 与原语的分工

| 层 | 文件 | 谁用 |
|---|---|---|
| 原语（COM 封装） | `ppt_driver.py` | 实现 `ops.py`；实现新操作时用 |
| **操作（动词）** | `ops.py` | **页面构建默认走这里** |
| 版式积木（几何解算） | `compose_page.py` | 需要"按 12 栏算坐标"时 |
| 效果（COM） | `add_effects.py` | 阴影/光晕/柔边；`--offline` 才写 XML |
| 改名（COM） | `name_shapes.py` | `Shape.Name`；`--offline` 是离线抢救 |
| 后处理（改 XML） | `inject_omml.py` | 公式兜底：OMML 在 COM 里没有接口 |

---

## 6. 渲染与核验（构建之外的两条命令）

```bash
python scripts/render_pages.py --deck output/x.pptx --out work/x/render   # 逐页 PNG + 联系表
python scripts/selfcheck.py --deck output/x.pptx --plan plan.json         # 可判定的检查
```

渲染是为了**看**，`selfcheck` 是为了**查**；两件事都要做，顺序是先渲染（边建边看），后自检。
案例库与评审作业书见 `21-visual-review-subagent.md`。

## 7. 两个会静默出错的地方

### 7.1 颜色：`ops.*` 收设计 RGB，`ppt_driver` 收 OLE(BGR)

```python
ops._shape(..., fill=0x123A63)        # 设计 RGB：#123A63
drv.add_shape(..., fill_rgb=0x63123A) # OLE：字节倒序
```

传错**不会报错**，只会把 navy 变成 rust。
`ops` 内部统一用 `_ole()` 转换；直接调 `ppt_driver` 时，**先 `ole(rgb)` 再传**。

### 7.2 清空动画：`MainSequence.Clear()` 会静默失效

实测：调用后动画计数从 40 变成 **71**（拒绝执行但不报错）。改用：

```python
drv.clear_animations(slide)   # 逐个删除并断言 Count == 0，失败会抛异常
```

### 7.3 本机 PowerPoint 打不开 `a14:m`

OMML 是硬规则，但如果本机 PowerPoint 版本太老（实测 14.0 打不开 `a14:m`），
只能二选一，**必须在交付说明里写明**：

1. 改用**图片型公式**（不可编辑，但显示正确）；
2. 保留 OMML，交付时注明"需要 PowerPoint 2016 及以上"。

不要让文件在别人机器上打不开却不吭声。

## 8. 三个静默失败的坑（实测）

1. **`ops.page_numbers` 在空白版式上可能不落盘**：可见性回读是 -1，但 XML 里没有
   `<a:fld type="slidenum">`。空白版式没有页码占位符时，请改用带页码占位符的版式，
   或把页码做成一个明确的文本框（并在交付说明里注明"手打页码，删页需手动改"）。
2. **`Font.Baseline` 静默无效**：想用它做上下标会把 `m/s²` 退化成 `m/s2`。
   需要真上下标时用 `ops.text_formula()`（内部走 `Font.Subscript/Superscript`）。
3. **参数名不统一**：`three_line_table` 用 `cn_font/en_font`，`bar_row` 两套都收（`cn/en` 为兼容别名）。
   新动词一律用 `cn_font/en_font`。

## Origin 出图（可选，装了就优先）

```bash
python scripts/origin_figure.py --csv work/x/data.csv --out work/x/fig.emf     --kind line --x 1 --y 2,3 --xlabel "t / s" --ylabel "y / mm"
```

- 输出 **EMF**（矢量）优于 PNG：插进 PPT 后缩放不糊；
- `--kind`：`line`(200) / `line-symbol`(201) / `scatter`(202) / `bar`(203)；
- 用 `Origin.ApplicationSI` 连接已开的实例，**只建新窗口、不 `doc -n`**，
  不会清掉用户正在编辑的工程；
- 尺寸在 PPT 端按 bbox 缩放：`layer.width/height` 会把图缩到页面一角，
  `page.width/height` 在本版本导出空图（实测 320 字节），两者都不要用。

没装 Origin 时退回 matplotlib 出图（`06-figures-and-formulas.md`），
但**图注与刻度风格要向 Origin/参考件靠**：刻度朝内、无网格、图例细线。

**进程卫生**：`origin_figure.py` 每次跑完会 `Quit()`，并在 2 秒后
`taskkill /IM Origin64.exe /F`——Origin 的 Quit 是异步的，不强制收尾会残留
250MB 的隐藏实例（实测一次探测就攒了 29 个窗口、一个进程）。批量的前提是
**你此刻没用 Origin**；正在用就设 `ACADECK_ORIGIN_KEEP=1` 跳过退出。

## 逐页会话（推荐的主路径）

```bash
python scripts/page_session.py --deck work/x/deck.pptx page --title "现象"
python scripts/page_session.py --deck work/x/deck.pptx text --name "#s4-claim" --bbox 80,120,700,60 --text "..."
python scripts/page_session.py --deck work/x/deck.pptx chart --name "#s4-c" --bbox 520,140,380,240 --series "实验:1,3,2"
python scripts/page_session.py --deck work/x/deck.pptx origin --name "#s4-f" --bbox 520,140,380,240 --csv work/x/data.csv --y 2,3
python scripts/page_session.py --deck work/x/deck.pptx render     # 去看这一页
python scripts/page_session.py --deck work/x/deck.pptx done       # 收尾
python scripts/check_build_log.py --deck work/x/deck.pptx         # 过程体检
```

命令：`page` / `text` / `deco` / `chart` / `origin` / `render` / `done` / `status`
/ `query` / `check`。

**先看再摆**（不再心算坐标）：

```bash
python scripts/page_session.py --deck work/x/deck.pptx query        # 列出本页已有元素
python scripts/page_session.py --deck work/x/deck.pptx text --name "#s4-claim"        --below "#s4-title" --text "计时偏长 2.77 ms"                 # 锚点摆放
python scripts/page_session.py --deck work/x/deck.pptx chart --name "#s4-c"        --right-of "#s4-claim" --series "实验:1,3,2"
python scripts/page_session.py --deck work/x/deck.pptx check         # 重叠/越界/超边距
```

锚点：`--below` / `--right-of` / `--align left|right|top|bottom --to <名字>`；
给了锚点就不用 `--bbox`。摆完自动回读真实 bbox 写进 `build.log`。
状态在 `session.json`，动作在 `build.log`；两个文件都在 deck 旁边，不串台。

**WPS 陷阱（本机实测）**：`Word.Application` 与 `Word.Application.16` 都被 WPS 抢注，
`Name` 报 "Microsoft Word"、`Version` 报 14.0，`Path` 才是真相
（`Kingsoft\WPS Office\...`）。用 `word_equation.real_word()` 拿真 Word；
它校验路径，拿不到就抛错，绝不静默用 WPS。
