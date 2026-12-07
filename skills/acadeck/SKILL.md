---
name: acadeck
description: "学术报告与 CUPT 答辩用的原生 PPT 生产流程。当用户要做学术汇报、论文宣讲、竞赛答辩、组会报告、课堂展示，或要求把论文/研究内容变成 .pptx，或要求给已有 PPT 加平滑切换与动画、改配色去 AI 味、重构大纲、准备装置图与公式、原生插页同步或并行合稿时使用。产出为 PowerPoint 原生可编辑文件，走 Morph 分页与逐页审核，不生成网页、不贴截图。"
---

# acadeck — 学术答辩 PPT 生产流程

## 这个技能解决什么

AI 做 PPT 的五个通病：**风格 AI 味、元素单一（方框箭头）、没有动画导致平铺直叙、反馈慢渲染错、整体生成不可编辑**。

本技能用四条设计约束对治：

| 约束 | 对治 |
|---|---|
| 对象由 PowerPoint **原生**创建（COM/原生驱动，非猜 XML） | 不可编辑、兼容性差 |
| **一个逻辑页 = 多个物理页 + Morph** | 平铺直叙、没有动画 |
| **配置与判断文件化**（配色/语言/审核清单都是 md） | AI 味、张扬、主次不分 |
| **每阶段有子代理审核 + 可预览回环** | 反馈慢、渲染错误多 |

## 硬规则（全局，任何阶段不得违背）

1. **不生成网页**。禁止 HTML → 截图 → 贴图路线。产物必须是可编辑的原生对象。
2. **不用 Unicode emoji**。所有图标从 `assets/icons/` 的图标集里取（FontAwesome 类）。
3. **不把 markdown 塞进文本框**。公式走公式对象，正文走原生文本框，逐 run 设置。
4. **不猜动画词表**。任何 `presetID`/切换效果必须先查 `data/animation_presets.json`、`data/transitions.json`；查不到就失败，**不许降级成 fade**。
5. **不跳过审核**。Stage 2 大纲审核、Stage 7 视觉审核必须由**独立子代理**完成，作者不能自审通过。
6. **一个物理页只讲一件事**，信息量按 **10 秒可读完** 控制。页数由**时长**推导
   （见 `27-length-and-pagination.md`），**任何"就做 N 页"的指令都要先核对时长**。
7. **不在幻灯片正文里留元话语**（"这一页将讲…""按用户要求…"）。讲稿备注可以。
8. **每完成一个阶段落盘一次**，产物进 `work/`，可被下一阶段和审核子代理读取。
9. **原生、不重编译**：`work/deck.pptx` 是**唯一事实源**，所有阶段都是**增量修改**它，不得"从大纲重新生成一份"。改 3 页就只动 3 页。
10. **建页一页一次**：`page_session.py` 建页，每页渲染后进入下一页（见"逐页建、逐页看"）。脚本只提供**可复用函数**，不许一次生成多页后只看终评；此后一切改动都是对同一个 `deck.pptx` 的编辑。验收用语义指纹（`reconcile_deck.py --fingerprint`），**不要用字节比对**（PowerPoint 每次保存都会重排 id，实测 22/53 个 part 字节不同但语义一致）。
11. **计划与成品同步**：构建结束时 `verify_deck --plan plan.json` 的**页数必须相等**，否则判阻塞（计划与成品页数不等，会让所有按页对齐的检查错位）。
12. **改驱动先跑契约测试**：`python scripts/test_native_contract.py`（10 项，需要本机 PowerPoint）。它守的是"建稿时最容易踩、且不报错"的五个契约。
13. **不覆盖用户版本**：用户可能自己在 PowerPoint 里改过。收到回稿先另存工作副本，再用对账器读改动。

---

## 已有原稿的局部修订

用户要改标题、换图、插页、同步讲稿或合并并行修改时，优先用 [原生修订与合并手册](references/35-native-revision.md) 中的 scripts/native_revision.py。先读原生页和对象 ID，再按指定字段改动。查页和写入前自动显示用户改动，保存核验后自动留快照。插页会自动同步逻辑页码、讲稿与提纲。已有工作稿的局部修订直接进入对应工作，不需要重新走首稿阶段。

用修改单和素材并行提交，通过 merge 检查同字段冲突，由一处 COM 会话写回当前稿。PowerPoint 原生保存后检查未选中的对象、备注、切换和动画。布局与放映效果还要看预览。

多真人和 Agent 要同时操作时，先看 [协作方式](references/36-collaboration.md)。已有共享 PowerPoint 稿可接 Office.js 写入会话，独立分支可用 Git worktree 和 PR 审查。实时入口只处理公开接口支持的对象属性，完整原生稿走现有预演与保存核验。

---

## 流水线：阶段是门，按序推进

**加载本技能后，按 S0 → S1 → S2 → S2R → S3 → S4 → S5 → S6 → S7 → S8 的顺序往下走**，
每个阶段产出 `work/` 里的一个文件，作为下一阶段的输入。

- 阶段之间是**门**：`⛔` 标出的门没过，不许进下一步。
- 下游发现上游有问题，**打回去改上游**，不许就地打补丁。
- 用户口述需求里"零/一/二/…/八"就是下面这九个阶段，一一对应，顺序不可换。
- 每个阶段末尾都有"完成判据"清单，逐条勾完才算过。

## 路由：九个阶段

按顺序执行，每个阶段的**执行手册**在 `references/` 下。不要跳阶段；跳阶段会让后面的审核失去依据。

| 阶段 | 名称 | 执行手册 | 产出 | 阻塞门 |
|---|---|---|---|---|
| **S0** | 需求记录 | [`references/00-requirements-intake.md`](references/00-requirements-intake.md)、[`28-step-s0-brief.md`](references/28-step-s0-brief.md) | `work/brief.md` + `work/brief.json` | ⛔ brief 未确认不进 S1 |
| **S1** | 配色·模板·素材体系 | [`references/01-color-and-templates.md`](references/01-color-and-templates.md)、[`02-academic-color-theory.md`](references/02-academic-color-theory.md)、[`29-step-s1-theme.md`](references/29-step-s1-theme.md) | `work/design_spec.md`、`work/theme.json` | ⛔ 设计规范未定稿不进 S2 |
| **S2** | 全文思路与大纲 | [`references/03-outline-design.md`](references/03-outline-design.md)、[`30-step-s2-outline.md`](references/30-step-s2-outline.md) | `work/outline.md` | ⛔ 审核子代理未通过不进 S3 |
| **S2R** | 大纲审核（子代理） | [`references/04-outline-review.md`](references/04-outline-review.md) | `work/outline-review.md` | 打回则回 S2 |
| **S3** | 原生创作·目录先行（**建页一页一次，每页渲染后进入下一页**） | [`references/11-native-build-and-toc.md`](references/11-native-build-and-toc.md)、[`deck_ops`](scripts/deck_ops.py)、[`31-step-s3-build.md`](references/31-step-s3-build.md) | `work/deck.pptx`（骨架） | — |
| **S4** | 逻辑页 → 物理页 + 动效意图 | [`05-pagination-and-motion.md`](references/05-pagination-and-motion.md)、[`27-length-and-pagination.md`](references/27-length-and-pagination.md) | `work/plan.json` | ⛔ 每处意图不晦涩不进 S5 |
| **S5** | 素材准备（装置图/公式） | [`references/06-figures-and-formulas.md`](references/06-figures-and-formulas.md)、[`17-material-and-figures-subagent.md`](references/17-material-and-figures-subagent.md)、[`32-step-s5-assets.md`](references/32-step-s5-assets.md) | `work/assets/`、`work/formulas.json` | — |
| **S6.5** | **回灌**（用户改过之后） | [`references/18-native-roundtrip.md`](references/18-native-roundtrip.md)、[`19-diff-and-history.md`](references/19-diff-and-history.md) | `work/<p>/snap_*.json` + `diff.json` + `diff.md` + `to-plan.md` | ⛔ 未对账不许继续改 |
| **S6** | 动画·元素·多轮迭代（一页一页改） | [`references/07-elements-and-continuity.md`](references/07-elements-and-continuity.md)、[`15-composable-blocks.md`](references/15-composable-blocks.md)、[`33-step-s6-page-iterate.md`](references/33-step-s6-page-iterate.md) | 逐轮 `work/deck.pptx` | — |
| **S7** | 视觉审核（子代理） | [`references/08-review-visual.md`](references/08-review-visual.md)、[`34-step-s7-review.md`](references/34-step-s7-review.md) | `work/visual-review.md` | 不通过则回对应阶段 |
| **S8** | 渲染复核·交付·润色 | [`references/09-language-polish.md`](references/09-language-polish.md) | 最终 `.pptx` | — |

### 附：文字也要过一遍（`check_copy.py`）

幻灯片上的"AI 味"是能查的：防御句、对举、假转折、口号收尾。规则见
《自然语言写作规则》，摘要在 `references/22-copy-style.md`。

```bash
python scripts/check_copy.py --plan work/x/plan.json    # 构建阶段改 plan 更便宜
python scripts/check_copy.py --deck output/x.pptx       # 定稿前确认落地文字
```

`warn` 必须改；`tip` 看情况。它已接进 `selfcheck.py`（`check_copy` 一行）。

### 附：S7.5 视觉核验必须由**二级子代理**做

分数只是参考（`score_layout` 抓不到审美）。定稿前必须有一双没参与构建的眼睛：

```
主 agent
   ├─ 派「构建者」子代理（独立上下文）→ 建 deck、渲染、自检
   └─ 派「评审者」子代理（**另一个独立上下文，与构建者互不相识**）
        只给它：图片 + plan.json + references/21-visual-review-subagent.md
        ← 它回 findings.json（页号/严重度/位置/证据/修法）
   构建者按 findings 修 → 再渲染 → 最多两轮
```

> **重要**：多数运行环境的子代理最多只能再派生一层（`subagent depth 2 exceeds
> maxDepth 1`），"构建者自己去派评审"会直接失败。所以核验由**主 agent 派兄弟 agent**
> 完成——关键是"评审者没参与构建"，而不是"必须是孙子"。

**硬规则**：

1. 核验者**不参与构建**，也不允许改文件；它只出结论；
2. 交给它的**只有图片和 plan**，不给构建者的辩解（否则会被带着走）；
3. 每条结论必须能对上 `21` §3 的案例库；对不上的只能是 `tip`；
4. 两轮之后仍存在的 `warn` 写进交付说明，标 `accepted`，不要无限轮回。

渲染：

```bash
python scripts/render_pages.py --deck output/x.pptx --out work/x/render
# -> p01.png… / sheet.png / index.json
```

### 附：什么时候停手（防打磨死循环）

实测：反复"再改一点"会耗掉 1~2 小时，而最后一次改动只提高 0~2 分。
硬规则——**满足下面任一条就停止打磨，直接进 S7.5**：

1. `selfcheck` 里 `verify_deck` 为 `0 block`，且 `score_layout` ≥ 88，且 `check_copy` 为 `0 warn`；
2. 连续两次改动让分数变化 ≤ 2 分；
3. 已建完计划页数，且每页都渲染看过一遍。

停止打磨≠跳过评审：S7.5 仍然必须做。分数只是及格线，**评审者的意见才是修改依据**。

### 附：自检只有一个入口

收尾不要背四条命令，跑这一条：

```bash
python scripts/selfcheck.py --deck output/x.pptx --plan work/x/plan.json
```

它依次跑 `verify_deck`（可带 `--plan`）、`score_layout`、`probe_deck`、`verify_plan`、`name_shapes`，
输出一张表；`--strict` 时告警也算失败。
其中命名检查走 **COM**（`Shape.Name` 只读回读，和真正改名用的是同一条路）；机器上没有 PowerPoint 时
自动退回 `--offline` 读包，并在表里标成 `naming(offline)`——离线读是为了降级，不是为了默认。
（`run_tests.py` 是**技能自身**的回归测试，改脚本后才需要跑；交付 deck 只需 `selfcheck.py`。）

### 附：没有子代理可用时怎么办

S2R（素材/图）与 S7（评审）理想上由独立子代理做，但在"当前会话不允许再分派"时：

1. 自己做完，但在交付说明**顶部写明偏差**："S7 由构建者自审，未做独立评审"；
2. 至少换一次"视角"：`selfcheck.py` 跑一遍 + 逐页渲染图看一遍，两件事分开做；
3. 不要把"自测看过觉得行"写成"已通过评审"。

### 附：一个逻辑页一个子代理（主 agent 只做美术指导与验收）

**粒度**：一个**逻辑页**一个页代理。一个逻辑页可以含多张物理页（同一动画的平滑过渡、
同一张图的三个状态），这些**必须由同一个代理**完成——它们是强关联元素，拆开就散了。
示意图、复杂光路、SVG 另派**画图子代理**（它的循环更长：草图 → 渲染 → 对案例 → 再改）。

为什么必须这样：一页要做好 = 画 + 看 + 改，这个循环要有预算。把 30 页塞进一个上下文，
代理没有余力琢磨图怎么画，也无法评估自己画得好不好，问题只能堆到最后一轮评审。

页代理任务书模板见 `references/13-subagent-prompts.md`；它必须用
`page_session.py --agent <自己的名字>` 干活，`build.log` 会记下每一页是谁做的。

**验收**：

```bash
python scripts/check_build_log.py --deck work/x/deck.pptx --main-agent lead
```

每页必须 `looked`——即「建 → 渲染 → 收尾 → 页级评审」四件事齐全，
且**同一页只有一个代理**（`multi-agent` 会报红）；主 agent 亲手做的页报 `main-agent`。

### 附：逐页建、逐页看（批量脚本允许，批量交付不行）

规则说的是**过程**，不是禁止写脚本：

- ✅ 允许多页共用的**函数**（配色、页头、表格样式），也允许把重复动作写成小脚本；
- ❌ 不允许"一次调用生成多页，然后只看最终评分"。每一页都必须**单独建出来、单独渲染看过、单独收尾**。

命令级做法（`page_session.py`，状态存在 `session.json`，每次调用只做一件事）：

```bash
python scripts/page_session.py --deck work/x/deck.pptx page --title "现象"
python scripts/page_session.py --deck work/x/deck.pptx text --name "#s4-claim"        --bbox 80,120,700,60 --text "计时偏长 2.77 ms" --size 20 --bold
python scripts/page_session.py --deck work/x/deck.pptx deco --kind band --side left
python scripts/page_session.py --deck work/x/deck.pptx query       # 先看本页已有什么
python scripts/page_session.py --deck work/x/deck.pptx text --name "#s4-claim"        --below "#s4-title" --text "..."                            # 锚点摆放，不猜坐标
python scripts/page_session.py --deck work/x/deck.pptx render      # 出这一页的图，去看
python scripts/page_session.py --deck work/x/deck.pptx check       # 重叠/越界/超边距
python scripts/page_session.py --deck work/x/deck.pptx done        # 删空占位符 + 缩框
```

`build.log` 记录每个动作，`check_build_log.py` 按页判「建→看→收尾」：

```bash
python scripts/check_build_log.py --deck work/x/deck.pptx
```

**为什么必须这样**：一次生成十页会把排版错误一起写进文件，事后只能靠评分器兜；
评分器测不出"这页没人看过"。逐页做时，问题在页面上就被发现。

### 附：整个构建只开一个文件、一个窗口

**一份工作文件**：`work/<任务>/deck.pptx` 是全程唯一的编辑对象。不复制第二份、
不"试试看"另存一个、不为了对比开两个窗口。

- 想试效果：在同一份里加一页，看完不满意就删掉；
- 想回退：用 git 或 `19-diff-and-history.md` 的历史，不靠"另存一份"；
- 驱动默认**不抢焦点**：只有 `ACADECK_WATCH=1` 时新增页才跟到当前页；
- 打开时如果这份文件已在 PowerPoint 里，直接复用那份，不新开窗口。

反复开关窗口会打断正在用电脑的人，也慢（冷启动 5 秒 vs 复用 1 秒）。

**看得见在建的东西**：逐页建时窗口保持**普通视图 + 60% 缩放**——左侧缩略图列出已建的每一页，
主视图跟着当前编辑页走（编第 5 页时前 4 页都在缩略图里）。测试/CI 用 `ACADECK_HIDE_PPT=1` 静默。

### 附：页数由时长推导，不许拍脑袋

"1 页/分钟"这条经验值没有出处，不要用它定页数。
实测 [CUPT2026 决赛](https://www.bilibili.com/video/BV1J38g66ERH/)（14 min）页码到 **37**，
即 **2.6 页/分钟**；本技能成品在 1.0–1.6 页/分钟，节奏偏慢一倍。

先算再建：

```
不用 Morph（CUPT 常见）：物理页 ≈ 时长(min) × 2.0 ~ 2.6
用 Morph（一个逻辑页拆 1.5 ~ 1.8 张物理页）：逻辑页 ≈ 时长(min) × 1.0 ~ 1.4
```

写进 `plan.json`：每页给 `duration_sec`，总和必须接近目标时长（±10%）。
`verify_plan.py` 会按"逻辑页 / 分钟"报 `page-cadence`：**<0.7 太拖、>2.2 太赶**。

### 附：有模板时，用"实例页替换"，不要从白纸重画

模板的价值在**它已经排好了的示例页**。人类用模板的动作是：**打开 → 找一张最像的页 →
换字**。所以有模板时走这条：

```python
import template_flow as tf
pres  = tf.open_template(tpl, out_path="work/x/deck.pptx")   # 复制一份再开，模板只读
pages = tf.list_example_pages(pres)                          # 每页是什么结构
# 挑最接近目标的一张，复制成新页，再换字（保留字号/位置/装饰）
tf.clone_page(pres, src_index=3)
tf.replace_text(pres.Slides(4), {"ph:title": "结论", "ph:body": "…"})
```

要点：

1. **`ph:title` / `ph:body` / `ph:subtitle`** 按占位符类型定位；模板里的提示文字
   （"单击此处添加标题"）不在 `TextRange.Text` 里，按字面匹配会**静默换不掉**；
2. 换字只改文本范围，**字号、颜色、位置、装饰全部保留**——这就是"用模板"的意义；
3. 不需要的示例页用 `delete_pages` 删掉，别留着当装饰；
4. `open_skeleton`（删光示例页再重建）只在**模板与内容完全不匹配**时才用。

### 附：建一页，看一眼（不要攒到最后）

坐标按算出的值摆，**每建完 1~2 页就渲染一次**核对：

```python
drv.export_page(slide, "work/png/p04.png")   # 1600×900，约 1 秒
```

实测代价对比：逐页看 ≈ 每页 1 秒；攒到 12 页看完再返工 ≈ 重做 3~4 页。
典型翻车：一个 300pt 的圆把标题句盖住了——截图里一眼就能看出，算坐标看不出来。

### 附：画页面先查操作目录（不要手摆形状）

**默认走 `ops.py` 的动词，而不是 `ppt_driver` 原语。**

| 层 | 文件 | 什么时候用 |
|---|---|---|
| 操作（动词） | [`scripts/ops.py`](scripts/ops.py)、[`references/20-operations.md`](references/20-operations.md) | **画任何元素都先查这里** |
| 逐页会话 | `page_session.py`（状态 `session.json`，日志 `build.log`） | **建页的唯一入口** |
| 原语 | `ppt_driver.py` | 实现 `ops.py`，或目录里确实没有时 |
| 公式兜底 | `inject_omml.py --verify`（失败退 `ops.text_formula`） | OMML 在 COM 里没有接口 |

```bash
python scripts/ops.py --list                       # 有哪些动词
python scripts/ops.py --describe picture_in_shape  # 怎么用、什么时候别用
```

**硬规则**：手写 5 个以上 COM 调用去重复一件"目录里已有的事"，等于制造不一致——
命名会飘、默认值会串、下一个 agent 看不见。缺操作就**补进 ops.py + 20 号 + 测试**。

### 附：没有"一次生成多页"这一步（结构约束，与上文同义）

**流程里不存在"把计划整体编译成 deck"的阶段。** 脚本只做三类事：

| 允许 | 工具 | 说明 |
|---|---|---|
| 建**空页**（可一次建多张） | `deck_ops.py add-blank --layout X --count 3` | 只建页面外壳，不填内容 |
| 页面级结构操作 | `deck_ops.py clone/move/swap/delete` | 复制、移序、交换、删除，全是原生操作 |
| 对既有对象做精确修改 | `ppt_driver.py` 各方法 | 一次改一个对象，改完即保存 |

**不允许**：写一个脚本把 20 页内容一次性生成出来。那样的脚本一旦存在，
用户改过的东西会在下次运行中被覆盖，等于退回"重编译"。

`compose_page.py` 是**历史工具**（规格→编译整页），已从生产流程移除，仅留在 `docs/` 说明里；
建页一律走 `page_session.py`。

### 附：词表（被 S4/S6 引用，不要单独读）

- [`references/10-animation-vocabulary.md`](references/10-animation-vocabulary.md) — preset/transition/filter 词表的使用手册
- `data/animation_presets.json`、`data/transitions.json`、`data/filter_vocabulary.json`

### 附：原生与回灌（本技能与"重编译型"技能的根本区别）

- [`references/18-native-roundtrip.md`](references/18-native-roundtrip.md) — 为什么 pptx 是事实源、S6.5 回灌环、能识别/识别不了的改动
- [`references/19-diff-and-history.md`](references/19-diff-and-history.md) — git 的快照/哈希/相似度配对机制，以及 deck 差异为什么同构（含"必须不同"的三处）
- 对账（S6.5 三步）：`snapshot_deck.py`（两侧快照）→ `diff_deck.py`（增/删/移/改 + 配对方式，出 `diff.json` / `diff.md`） → `diff_to_plan.py`（映射到逻辑页与过期 `claim`，出 `to-plan.md`，**不改** `plan.json`）；页序/切换/动画另用 `reconcile_deck.py work/last_delivered.pptx work/deck.pptx`
- **硬规则**：改字→写回 `plan.json` 的 text；挪位→写回 `bbox`；增删形状→改 `elements`；**永远不要重新生成整份 deck**

### 附：可拼接积木（S6 的版面来源，别每页从零摆）

- [`references/15-composable-blocks.md`](references/15-composable-blocks.md) — 16 个积木 + 12 列网格 + 7 条组装纪律
- `data/blocks.json`（积木定义）、`assets/page-specs/*.json`（可跑的例子）
- 过程体检：`python scripts/check_build_log.py --deck work/x/deck.pptx`
- **硬规则**：克制的是颜色，不是版式；相邻两页骨架不得相同

### 附：图标集（每个含图标的页面都要用）

- `assets/icons/` — 93 个精选图标（FA Free solid，CC BY 4.0），带中文标签
- 取用：`python scripts/icon_pick.py --search <中文关键词>` 或 `--for <页面角色>`
- **硬规则**：禁止 emoji；图标可作装饰但**不得替代文字标签**；每页 ≤1 个

## 子代理编排（硬规则，不是可选）

**本技能必须多开子代理。** 主 agent 只做编排与验收，不亲自做审核、不亲自画图。理由：审核要"观众视角"，画图要"独立自检环"，同一上下文里做不到。

| 阶段 | 必须派的子代理 | 它读什么 | 它交什么 |
|---|---|---|---|
| S0 之后 | **材料/素材**（若输入是论文或旧稿） | 论文/旧稿/照片 | `work/materials/*` + 素材清单 |
| S2R | **大纲审核** | `outline.md` + `brief.md` + `04` | `outline-review.md` |
| S5 | **素材与示意图** | `plan.json` + `design_spec.md` + `17` | `work/assets/*` + 渲染自检图 |
| S6 | **页面执行**（按批 3~5 页） | `plan.json` + `blocks.json` + `07` | 增量 `deck.pptx` + `iterations.md` |
| S7 | **视觉审核** | 渲染图 + `plan.json` + `08` | `visual-review.md` |
| S8 | **语言润色** | `text-dump.md` + `09` | `polish-log.md` |

**硬规则**：

1. **审核类（S2R/S7）不得由作者自审**——必须新开子代理，且不要把自检结论告诉它。
2. **素材类子代理必须自己会画示意图**——交给它 [`17-material-and-figures-subagent.md`](references/17-material-and-figures-subagent.md)，里面写了"一眼 AI 的四个死因"和"五步画法 + 12 条自检清单"。它交付前必须自己渲染、自己看图、自己改。
3. **页面执行子代理只读 `plan.json`**，不许改大纲与页面结构；要改就打回 S2/S4。
4. 每个子代理只给一个阶段的任务；给多了它会替你改上游。
5. 派活话术用 [`13-subagent-prompts.md`](references/13-subagent-prompts.md)，不要临场即兴。
6. **同一时刻只让一个子代理驱动 PowerPoint**：驱动已内置跨会话文件锁（`scripts/ppt_lockd.py`），抢不到会明确报错，不要绕过。

### 附：子代理派活

- [`references/13-subagent-prompts.md`](references/13-subagent-prompts.md) — S2R / S6 / S7 / S8 四个可直接复制的提示词
- **硬规则**：审核类（S2R/S7）必须交给独立子代理，作者不得自审

### 附：领域手册（CUPT 场景必读，其余场景可跳过）

- [`references/12-cupt-playbook.md`](references/12-cupt-playbook.md) — 展示五条铁律、线性结构、物理图像/理论分档/实验可信度，以及参考件自身的正反例

---

## 阶段间的数据契约

所有阶段共享 `work/` 目录，靠文件传递，不靠对话记忆：

```
work/
├─ brief.md / brief.json         S0 → 全体
├─ design_spec.md / theme.json   S1 → S3/S6/S8
├─ outline.md                    S2 → S2R/S3
├─ outline-review.md             S2R → S2
├─ plan.json                     S4 → S5/S6/S7   ← 核心：每页要什么
├─ assets/                       S5 → S6
├─ formulas.json                 S5 → S6
├─ deck.pptx                     S3/S6 增量修改的同一个文件
└─ visual-review.md              S7 → S6
```

**硬规则 · `plan.json` 是单一事实源**：S6 开始动效与元素时，只读 `plan.json`，不改大纲。要改大纲就回 S2 并重跑审核。

---

## 与其它技能的关系

- **不重复实现**通用 OOXML 知识：动画词表的原始证据来自 ppt-master 的逆向表与本仓库 `data/`（见 `docs/reference-deck-analysis.md`）。
- **不依赖 python-pptx 建对象**：python-pptx 只用于**读取与校验**（`probe_deck.py`），因为它在建文本框/占位符/公式时有已知缺陷（无法正确处理度量与继承）。
- 需要**渲染截图**做视觉审核时，用 PowerPoint/WPS 自身导出，不用网页渲染。

## 失败处理

1. 原生通道不可用（没装 Office/WPS）→ 按 `03-native-authoring-routes.md` 的降级链走，**每一步降级都要在报告里写明丢了什么能力**。
2. 动画写不进去 → 先查词表，再查 `p:timing` 的 `spid` 是否指向真实形状，最后才考虑换效果。**不许静默失败**。
3. 渲染报错 → 定位到具体物理页，回退该页重做，不要重做全篇。
