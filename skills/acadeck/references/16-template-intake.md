# 16 · 模板接管清单（Template Intake）

> 面向执行 agent：**选模板 → `open_skeleton` → `list_usable_layouts` → `add_blank_pages` → 逐页填内容**。
> 五步之外的"批量生成整份 deck"不在本流程里：**脚本只建空页，不生成内容**。
>
> 配套：
> - [04b-template-e2e.md](../../../docs/04b-template-e2e.md)（5 模板 × 17 步实测报告）
> - [04-templates-and-compatibility.md](../../../docs/04-templates-and-compatibility.md)（来源与许可核实）
> - [templates.json](../data/templates.json)（许可台账）· [`assets/templates/`](../assets/templates/)（入库文件 + `ATTRIBUTION.md`）
> - [`template_flow.py`](../scripts/template_flow.py)（本流程的唯一入口）· [`ppt_driver.py`](../scripts/ppt_driver.py)（底层 COM）

---

## 0. 一分钟版

```bash
# ① 一条命令：模板 → 0 页、16:9、可编辑的空白骨架（母版/版式全在）
python skills/acadeck/scripts/template_flow.py skeleton \
    skills/acadeck/assets/templates/cuhk-psychology-4x3.pptx \
    --out output/cuhk-16x9.pptx

# ② 看这个骨架里哪些版式真能用、各自适合干什么
python skills/acadeck/scripts/template_flow.py layouts output/cuhk-16x9.pptx
```

```python
# ③ 选版式 → 建 N 张空页（只建空页，不填内容）
from template_flow import open_skeleton, list_usable_layouts, add_blank_pages

skel = open_skeleton("skills/acadeck/assets/templates/cuhk-psychology-4x3.pptx",
                     "output/cuhk-16x9.pptx")
rows = list_usable_layouts(skel)                  # 只返回 placeholder_count > 0
add_blank_pages(skel, "Title and Content", 3)     # 3 张空壳页，标题/正文占位符都在
skel.save()

# ④ 逐页填内容 —— 这一步是 agent/作者做的，不是脚本
```

> **边界（写死）**：`template_flow.py` 只改**页面结构**与**画布尺寸**；不写文字、不改配色、不加动画。
> 内容必须一页一页填（`ppt_driver.fill_placeholder`），见 §5。

**该选哪个模板**（`assets/templates/_index.json` 是同一份数据的机读版）：

| 模板 | 页尺寸 | 可用版式 | 版式装饰 | 适合 | 署名 |
|---|---|---|---|---|---|
| `ppttemplate-minimal-green-16x9.pptx` | 16:9 | 11/11（8 个横向内容） | **0**（建页=白底） | 答辩/开题首选；观感靠 `clone_page` 复制示例页 | CC BY 4.0，必须署名 |
| `ppttemplate-biology-lab-16x9.pptx` | 16:9 | 11/11（8） | 0 | 实验类汇报（含图片占位版式） | 同上 |
| `ppttemplate-earthy-thesis-16x9.pptx` | 16:9 | 11/11（8） | 0 | 学位论文答辩，暖中性色 | 同上 |
| `scholar-cn-reference-16x9.pptx` | 16:9 | **3/7**：2 空白 + 1 竖排 | 0 | 只能整页复用/当视觉参考；**没有横向内容版式** | MIT |
| `cuhk-psychology-4x3.pptx` | **5.042×3.785 in** | 5/5（3 个横向内容） | 校徽水印 + 紫色顶带 | 学院风；**必须先 `open_skeleton` 归一** | MIT（README 另注 academic/personal only） |

`academic-ppt-template`（1 版式 / 0 占位符）**不入库**：按版式建页只会得到全空页，只能当风格参考。

---

## 1. 选模板：许可证闸门 + 可用性闸门

```python
import json
rows = {r["id"]: r for r in json.load(open("skills/acadeck/data/templates.json", encoding="utf-8"))}
r = rows[template_id]
assert r["license_allows_redistribute"] is True
assert r["verdict"] in ("deliverable",)
```

| 情况 | 动作 |
|---|---|
| 不在台账里 | **停下来登记**：按 `templates.json` 的字段补一条；许可没查到就写"未能核实"、`verdict=unusable` |
| `verdict=unusable` | 换模板。不要"先用着" |
| `verdict=reference_only` | 只能看版式，**不能**把文件/素材拷进交付件 |
| `verdict=deliverable` + CC BY | 交付件里必须有一行 credit：`Templates by ppttemplate.ai (CC BY 4.0)`（致谢页或交付说明） |
| MIT（CUHK / scholar） | 保留版权声明即可；CUHK 的 README 另有 "academic/personal use only"，按**最保守**解释只用于学术/个人场景 |

选完先看**装饰**：`python-pptx` 里 `master.shapes` 与 `layout.shapes` 中**非占位符**数量才是"装饰"。
实测：`ppttemplate-*` 三个模板的母版/版式装饰都是 **0**——按版式建页得到的是纯白底页，模板观感全在示例页上。
需要那种观感时，用 `clone_page` 复制示例页再改字，而不是指望版式。

---

## 2. `open_skeleton`：一条命令拿骨架

```python
skel = open_skeleton(template_path, out_path, size="16:9",
                     fit="stretch",          # "stretch" | "uniform" | "none"
                     font_scale=True, verify=True)
skel.describe()      # 测量事实：page_pt / masters / layouts / written_frames / notes
skel.save()          # 存回原路径（内部走 pres.Save()，不会删正在打开的文件）
skel.close()         # 不保存地关掉（配合 close_session() 释放 PowerPoint）
```

返回 `Skeleton`：`pres`（0 页的 COM deck）+ 测量事实；它同时可当 `deck` 传给本模块其它函数与 `deck_ops`。

### 2.1 它到底做了什么

```
open → 快照（母版+版式 frame / 字号）→ 设 PageSetup → 字号×min(sx,sy)
     → 按快照把每个形状写成 σ×原值（绝对坐标，最后写）
     → SaveAs → 从包里剥掉 slide part → 关档重开复读
```

| 观察 | 含义 | 动作 |
|---|---|---|
| 原页 5.042×3.785 in（CUHK） | 非 16:9，字号/几何全按 4:3 设计 | `open_skeleton` 自动归一：`sx=2.6446 sy=1.9817`，39 个形状重写 |
| 原页已经是 13.333×7.5 in | `σ≈1`，**不动几何与字号** | 只剥示例页；骨架=模板 |
| `fit="stretch"`（默认） | 相对位置完全保留（顶带满出血、校徽贴边），图片横向拉宽 33% | 学术汇报默认用它 |
| `fit="uniform"` | 不变形，但左右留白（4:3→16:9 时各 1.67 in） | 有圆形/校徽/印章必须不变形时用 |

### 2.2 三条实测坑（已写进代码）

1. **`PageSetup` 会让 PowerPoint 自己按 Maximize 拉伸**：`x*sx`、`y*sy`，母版/版式/页全拉，但**不动字号**。所以不能"设完尺寸再手动乘一遍"——会双倍。
2. **`spAutoFit` 空占位符会被压成一行**：这套模板每个占位符 `AutoSize=1`，改尺寸后正文框 `140.6 → 21.81 pt`。必须**改尺寸前快照、改完后写回绝对坐标**，而且**先写字号、后写 frame**（字号一变大，占位符又会按文字重算高度）。
3. **删最后一页 = 裁母版/版式**：`Slide.Delete()` 让 deck 到 0 页时，PowerPoint 立刻裁掉"未使用"的母版与版式（scholar 2 母版/7 版式 → 1/3，唯一带标题正文的版式被裁，且存活集合随删除顺序变化）。**0 页骨架必须靠"保存后剥 slide part"**，`open_skeleton` 已经这么做。

`verify=True` 会**关档重开**再逐个数 frame/字号/页尺寸/母版版式数量：PowerPoint 对 `SlideMaster.TextStyles(2)/(3)`、空母版占位符的写入是"接受、读回正确、保存即丢"，内存读回不能当证据。

---

## 3. `list_usable_layouts`：名字不可信，占位符才是证据

```python
rows = list_usable_layouts(skel)                  # 只返回 placeholder_count > 0
rows = list_usable_layouts(skel, kinds=["content", "two_column"])
for r in rows:
    print(r["index"], r["name"], r["kind"], r["suggested_use"], r["placeholder_count"])
```

返回按 `kind` 排序（封面 → 章节 → 内容 → 两栏 → 多区 → 图文 → 仅标题 → 空白 → 竖排），每行带
`index`（全局 1-based，`AddSlide` 用的就是它）/`name`/`placeholder_count`/`content_placeholders`/`kind`/`kind_label`/`suggested_use`/`vertical`/`placeholders`。

| `kind` | 判定 | 建议用途 |
|---|---|---|
| `title` | `ctrTitle+subTitle` | 封面，一个 deck 只用一次 |
| `section` | 名字含 Section/节/过渡，且 title+body | 章节过渡 |
| `content` | title + 1 个内容族占位符 | **建骨架优先拿它** |
| `two_column` | title + 2 个内容族 | 两栏对照、左文右图、内容+图注 |
| `multi` | title + ≥3 个内容族 | 四象限/矩阵，慎用 |
| `picture` | 含 `PICTURE(18)` | 图文页 |
| `title_only` | 只有 title | 整页大图/公式推导 |
| `blank` | 只有 date/footer/slide# | 空白底页 |
| `vertical` | 含 `VERTICAL_TITLE/BODY` | 竖排；**横向正文不要用**（填字会竖着排） |

规则：

1. **同名版式必须用 `index`**。scholar 有两个"空白"、两个"标题幻灯片"，按名字建页会 `ComError: layout name '空白' is ambiguous: 4:'空白', 7:'空白'`。
2. **`placeholder_count == 0` 的版式一律不列**：`AddSlide` 会给你一张全空页（`academic-ppt-template` 的 `DEFAULT`、scholar 的"标题和内容"都是这种）。
3. 版式数量多≠好：11 个里真正能做正文的通常 1–3 个。
4. 名字只作 tie-break。实测：名为 `Title and Content` 的版式可能 0 占位符；`DEFAULT` 也可能是 0。

---

## 4. `add_blank_pages`：只建空页

```python
pages = add_blank_pages(deck, layout_name_or_index, count=3, index=None)
```

- `count` 张、`index=None` 追加到末尾；指定 `index` 则插在那里。
- 返回新建的 `Slide` 列表（用 `SlideID` 前后对比确认，不会把"没建成"当成功）。
- 底层是 `Slides.AddSlide(index, layout)`：**只落地标题/正文**，版式上的 date/footer/slide# 不会出现在页面里。
- 用 `blank` 版式建页会得到 **0 个形状**的页（合法，别当失败）。
- 名字解析顺序：精确 → 忽略大小写 → 唯一子串；多个命中直接 `ComError`（用 `index`）。

> **这就是"脚本一次建多页"的唯一允许场景**：一次建 N 个**空壳**。任何"把大纲写进 N 页"的行为都不在本流程里。

---

## 5. 逐页填内容（agent/作者的活，不是脚本）

```python
from ppt_driver import PowerPointDriver, SaveFormat

drv = skel.drv                      # open_skeleton 已经持有 driver
slide = skel.pres.Slides(2)         # 刚建的空页
drv.fill_placeholder(slide, "title", "中文标题 / English Title",
                     cn_font="微软雅黑", en_font="Arial", size=28, bold=True)
drv.fill_placeholder(slide, "body", "第一段中文。\nSecond line in English.",
                     cn_font="微软雅黑", en_font="Arial", size=16)
skel.save()
```

四件事：

1. **一页一页来**。不要写"按大纲批量生成"的循环去设计页面；每页都要看渲染。
2. **中文一定给 `cn_font`**：主题 `major_ea` 普遍为空，不写就用系统默认（宋体/等线），换机器就变。
3. **继承优先**：不传 `size`/字体，文字完全继承版式——这是"像模板"的关键；只有要覆盖时才显式设。
   例外：CUHK 的标题占位符是 12pt **白字**（配紫色顶带），归一后 23.8pt，字号偏小，需要时显式给。
4. 定位失败时 `fill_placeholder` 抛的 `ComError` 会告诉你这页有什么：

```
ComError: no BODY placeholder on this slide (occurrence=0); present: TITLE, BODY
```

→ 说明选错版式了，回 §3 重选，**不要**在这里加文本框硬填。

其它内容元素：公式走 `inject_omml.py`（[06](06-figures-and-formulas.md)）；图/表走原生 `add_picture`；颜色用 `read_theme_colors()`；
动效只加 Morph（`set_morph`，3954），不要叠 entrance。排版规则见 [07](07-elements-and-continuity.md)、[05](05-pagination-and-motion.md)。

---

## 6. 页面结构操作：`clone / move / delete / swap`

这 4 个操作实现在 [`deck_ops.py`](../scripts/deck_ops.py)，`template_flow.py` **只做再导出 + 校验**（不重复实现）：

```python
from template_flow import clone_page, move_page, delete_page, swap_pages

clone_page(skel, 2, count=1, after=True)   # 复制第 2 页：对象、格式、动画、切换一起走
move_page(skel, 2, 4)                      # 1-based，两个方向都行
delete_page(skel, 3)                       # 返回被删掉的 SlideID
swap_pages(skel, 1, 2)                     # 只交换这两页的位置
```

每个操作都用 `SlideID` 做前后比对：`MoveTo` 被拒、`Paste` 剪贴板失败、删除没生效都会**抛 `ComError`**，不会静默通过。

`clone_page` 是"复用模板观感"的正路：`ppttemplate-*` 三个模板的版式没有装饰，`add_blank_pages` 只能得到白页；
要那种绿灰/暖色的版式观感，就复制一张示例页，删掉示例文字，再填自己的内容。

---

## 7. 保存 + 三重校验（**不许跳**）

```python
out = skel.save("output/deck.pptx")        # 或 skel.save() 存回骨架路径
```

| 检查 | 怎么查 | 期望 |
|---|---|---|
| 页尺寸 | `skel.page_size_pt` / python-pptx `slide_width/height` | `(960, 540)` pt / `12192000 × 6858000` EMU |
| 母版/版式 | python-pptx `len(slide_masters)` / `sum(len(m.slide_layouts))` | 等于模板（见 §0 表） |
| 页数 | `skel.slide_count` | 骨架 0；flow 按实际 |
| 结构与排版 | `python verify_deck.py output/deck.pptx` | exit 0；`no-transition` 是 warning |
| 视觉 | `slide.Export(png, "PNG", 1280, 720)` 后肉眼看 | 装饰在画布内、文字不溢出 |

**0 页骨架的例外**：`verify_deck.py` 对 0 页文件报 `ERROR: no slides found`（exit 1）——不是骨架坏了。
0 页骨架用 **`open_skeleton(verify=True)` 的自检（关档重开复读）+ python-pptx** 校验；要过 `verify_deck` 就先 `add_blank_pages`。

---

## 8. 常见报错 → 处置

| 报错 | 含义 | 处置 |
|---|---|---|
| `layout 'X' not found; available: …` | 版式名写错/不存在 | 用 `list_usable_layouts` 的 `index` |
| `layout name 'X' is ambiguous: 4:'X', 7:'X'` | 多母版同名版式（scholar 常见） | 用 `index` |
| `no BODY placeholder on this slide … present: none` | 版式 0 占位符 | 回 §3 重选；全空则改用 `clone_page` 复用示例页 |
| `present: VERTICAL_TITLE, VERTICAL_BODY` | 选到竖排版式 | 排除 `vertical=True` 的版式 |
| `PowerPoint opened … read-only` | 该文件已在同一 PowerPoint 里打开 | 先关掉，或用副本 |
| `masters/layouts changed across save` | 有人又用 `Slide.Delete()` 清页 | 0 页骨架必须走 `open_skeleton` 的剥 part 路径 |
| `DISP_E_EXCEPTION … Invalid enumeration value` | 枚举值错 | `.potx`=26、Morph=3954 |
| `RPC_E_SERVERCALL_RETRYLATER` / `0x80010108 已与其客户端断开` | 有弹窗，或另一个会话 Quit 了共享实例 | 关弹窗；重跑（`template_flow` 会重新绑定） |
| `AttributeError: <unknown>.Idx` | 想读 `PlaceholderFormat.Idx` | COM 不提供；用 `(type, occurrence)` |

---

## 9. 收尾（防孤儿进程）

```python
skel.close()                 # 关 deck，不保存
from template_flow import close_session
close_session()              # 退出本模块持有的 PowerPoint，返回 {"preexisting","leaked","remaining"}
```

- `leaked` 必须为空；`remaining` 里只应剩**用户自己开的** PowerPoint。
- 不要 `taskkill /IM POWERPNT.EXE` 一把杀——会杀掉别人的文档。本任务要求：**不动用户的 WPS**（`wpp.exe`）。
- 崩溃后重跑前，用 `drv.start(reclaim=True)` 或先确认僵尸 PID。
- 并行：本机由 `ppt_lockd` 发租约（`ACADECK_LEASE_TIMEOUT`）。借用别人实例时对方 `Quit` 会让你 `0x80010108`，重跑即可。

---

## 10. 记账（每次接管都要写回）

1. 新模板 → 在 `skills/acadeck/data/templates.json` 追加一条（字段见文件首条），并在 `assets/templates/` 放文件 + 同名 `.json` 元数据 + 更新 `_index.json` / `ATTRIBUTION.md`。
2. 许可证没查到 → `license` 写"未能核实"、`verdict=unusable`，**不要猜**。
3. 实测结果（页尺寸/版式数/占位符/装饰数/坑）写进元数据 `known_defects`，并在 [04b](../../../docs/04b-template-e2e.md) 留一行。
4. 用了 CC BY 模板 → 交付件/说明里加 credit：`Templates by ppttemplate.ai (CC BY 4.0)`。

## 附录 · 一页速查

```
选模板（许可证 + 装饰 + 署名）
   │
   ▼
open_skeleton ────────── 非16:9? 自动归一；0 页骨架（剥 slide part，母版/版式不丢）
   │                      自检：关档重开复读 frame/字号/页尺寸/母版版式
   ▼
list_usable_layouts ──── 只看 placeholder_count>0；同名用 index；竖排不用
   │
   ▼
add_blank_pages(count) ─ 只建空页（title/body 落地；blank 版式=0 形状页）
   │
   ▼
逐页填内容（fill_placeholder，一页一页；cn_font 必给）
   │
   ▼
clone / move / delete / swap（SlideID 校验）
   │
   ▼
save ──▶ verify_deck + python-pptx + 渲染 PNG（0 页骨架跳过 verify_deck）
   │
   ▼
close + close_session（leaked 必须为空）──▶ 记账（templates.json / _index.json / ATTRIBUTION.md）
```

## 9. 两条反直觉事实（实测）

### 9.1 "版式可用" ≠ "按版式建页就有模板的样子"

入库的 5 个模板里，**只有 CUHK 的版式带装饰**（紫带 + 校徽）。其余 4 个：

| 模板 | 母版装饰 | 版式装饰 | `AddSlide` 得到的页 |
|---|---|---|---|
| minimal-green / biology / earthy | 0（母版形状全是占位符） | 0 | **纯白底** |
| scholar | 母版 1：0；母版 2：1 组合 | 0 | 白底 |
| cuhk | 2 校徽水印 | 版式 1/2/4 有紫带 + 2 校徽 | 有观感 |

原因是行业常态：模板作者把观感做在**示例页自己的形状**里，而不是母版。

**所以想拿到模板观感，只有两条路**：

1. `clone_page()` 复制一张示例页 → 删掉不需要的形状 → 改字（**推荐**，最快）；
2. 手动把示例页的装饰形状搬进母版（一次性，之后所有空页都带）。

**不要**以为 `add_blank_pages` 就能得到预览里的样子——那只会得到白页。

### 9.2 删页可能顺手裁掉母版与版式

实测：`scholar` 删掉最后一页后，PowerPoint 把未使用的母版/版式**一起裁掉了**：
`2 母版 / 7 版式 → 1 / 3`，唯一"标题+正文"的横向版式被删。

**规则**：删页后必须复查 `list_layouts()` 的数量；若变少，说明设计资源被裁，
要从模板重新开骨架，而不是在残骸上继续。

## 10. 程序背景 vs 意义背景（别把"纯白母版"当成缺陷）

两个概念必须分开，否则会误判模板：

| | 程序背景 | 意义背景 |
|---|---|---|
| 是什么 | `p:bg` 填充、母版/版式上的形状 | 页面上**构成"地"的内容元素**：色带、栏线、底板、留白节奏 |
| 谁来提供 | 模板 | **积木**（`band` / `rule` / `plate` 与版面骨架） |
| 没有会怎样 | 页是白的 | 页"散"——元素浮在空中，没有依托 |

所以**纯白母版是正常起点**：意义背景本来就该由我们在页面上铺，而不是靠母版自带。
真正要避免的是"只有元素、没有地"——那正是 `06` §2.1b 说的"漂浮的灰盒子"。

**判据**：一页上如果找不到任何东西在充当"地"（一条通栏色带、一条基线、一块底板），
就该补一个 `band`/`plate` 积木，而不是去换模板。
