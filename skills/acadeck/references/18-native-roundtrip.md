# 原生与回灌：pptx 是唯一事实源

> 本文件定义 acadeck 与"常规 PPT 技能"最根本的区别，以及配套的回灌流程。
> **一句话**：我们不"生成"PPT，我们**改**PPT；人改过的版本能读回来，不靠下一轮对话猜。

---

## 1. 常规做法的三个后果

市面上的 PPT 技能大多走 `md / html / json → 渲染 → pptx`：

```
源文件  ──整体编译──▶  pptx
   ▲                     │
   └──── 人工只能改源文件 ◀┘（改 pptx 会被下次编译覆盖）
```

由此产生三个后果（P1/P3 的痛点）：

| 后果 | 表现 |
|---|---|
| **改动要整体重编译** | 改一个错别字，96 页全部重排，可能连带把别处改坏 |
| **用户的修改无法回传** | 在 PowerPoint 里调好了间距、换了措辞，下次生成全丢 |
| **反馈只能一轮一轮对话** | 不能说"你把第 7 页那个框往左挪 2mm"，只能描述，AI 再猜 |

## 2. acadeck 的契约

**硬规则 · 唯一事实源**：`work/deck.pptx` 就是事实源。所有阶段都是**增量修改**这一个文件，任何阶段都不得"从大纲重新生成一份新 deck"。

**硬规则 · 不重编译**：改 3 页就只动 3 页。逻辑页结构变了才回 S4，且仍是改同一个文件。

**硬规则 · 不覆盖用户版本**：用户可能直接在 PowerPoint 里改。收到回稿后**先另存为工作副本**再动，原件保底。

这三条带来的变化：

| 场景 | 常规技能 | acadeck |
|---|---|---|
| 用户改了一个标题 | 下次编译丢失 | `diff_deck.py` 报成 `changed`(text)，`diff_to_plan.py` 指向那一页，写回 `plan.json` |
| 用户挪了图的位置 | 丢失 | 报成 `moved`（带 `dx/dy/dw/dh` pt），同步 bbox |
| 用户加了两个形状 | 丢失 | 报成 `added`，补进 `elements` |
| 用户删了一页 | 报错/重排错乱 | 报成 `slides_removed`，回 S4 调页序 |

## 2.5 边界：哪一步生成，哪一步改

分工如下：

| 环节 | 性质 | 实测证据 |
|---|---|---|
| **S3 首次建骨架** | **程序化生成（一次性）** | 跑一次得到 9 页骨架；此后不再重跑 |
| **S6 逐页内容** | **增量修改同一个文件** | 每轮只动目标页，其余页对象不变 |
| **公式/阴影/裁剪（后处理）** | **就地改 XML** | 直接改 1 个 part：**1/53** 个包内文件变化 |
| **重跑整份生成脚本**（如 `demo_deck.py`） | **整份生成 —— 仅测试探针** | 两次构建字节层面 **22/53** 个 part 不同 |
| **用户改动回灌** | 读 diff、写回计划 | `snapshot_deck.py` + `diff_deck.py` 识别改字/挪位/增删并标注配对方式（页级另有 `reconcile_deck.py`） |

**两点边界：**

### ① 首次生成 ≠ 每次重编译

常规技能里，pptx 是**派生产物**：源在 md/html，改了源就必须重编，所以人改 pptx 是无意义的（下次会被覆盖）。
acadeck 里，pptx 是**文档本身**：第一次由脚本（通过 COM）建出来之后，脚本就退化为"客户端"，任何后续修改都是**对文档的编辑**，不是重新编译。

判据一句话：**能不能在不动上游的情况下，只改文档的某一页并让它长期有效？** 能，就是原生；不能，就是编译。

### ② 字节层面不可复现，不能拿它做验收

PowerPoint 每次 `SaveAs` 都会重排 id/时间戳，所以**两次完全相同的构建，包内会有 22/53 个 part 字节不同**（9 页 + 母版 + 11 个版式 + core.xml）。
这是它自己的序列化行为，与内容无关。

**硬规则**：验收用**语义指纹**，不要用字节比对。

```bash
# 单份：打印每页语义哈希（形状名+类型+几何+文本+切换+动画节点数）
python scripts/reconcile_deck.py deck.pptx --fingerprint

# 两份：逐页对比
python scripts/reconcile_deck.py a.pptx b.pptx --fingerprint
```

实测：两次独立构建 → `9/9 slides semantically identical`；用户改过一页的版本 → `8/9`。

### ③ 后处理的局部性是真的

`inject_omml.py`、`reconcile_deck.py` 这类**直接改 XML** 的操作，只触碰目标 part（实测 1/53）。
所以"精修"很便宜：它不经过 PowerPoint 的保存流程，不会把整包重写。

阴影/光晕/柔边与改名已经不走这条路了（2026-12-06 起：`Shape.Shadow` / `Shape.Name` 实测可写，
`add_effects.py` / `name_shapes.py` 默认 COM）。改 XML 的只剩公式兜底 `inject_omml.py`——
不是因为便宜，是因为 OMML 在 COM 里没有接口。

## 3. 回灌环：S6.5

在"用户看过一轮"之后、继续改之前，插一个阶段。**三步，一个都不能省**：

```
用户改过的 deck
      │
      ├─ ① snapshot_deck.py ──▶ snap_before.json / snap_after.json
      │                              │  逐页逐元素：id/名字/类型/bbox(pt)/文字 sha1/样式 sha1
      ├─ ② diff_deck.py ──────▶ diff.json + diff.md
      │                              │  增 / 删 / 移 / 改 四类 + 配对方式
      ├─ ③ diff_to_plan.py ───▶ to-plan.md
      │                              │  哪几个逻辑页要改、哪个 claim 可能过期（不改 plan.json）
      │                              ▼
      │                    按清单改 plan.json，把 diff.md 贴进 iterations.md
      └──────────────────────▶ S6 继续增量修改（同一个文件，**不整体重生成**）
```

### 命令（离线：不开 PowerPoint，不写 deck）

```bash
# 0) 用户版另存为工作副本，不要直接改原件
cp "用户回稿.pptx" work/deck.pptx

# 1) 快照：上一版交付物 与 用户版
python skills/acadeck/scripts/snapshot_deck.py \
    --deck work/last_delivered.pptx --out work/p08/snap_before.json
python skills/acadeck/scripts/snapshot_deck.py \
    --deck work/deck.pptx --out work/p08/snap_after.json

# 2) 差异：四类 + 配对方式（id → 名字 → 位置），json 给工具、md 给人
python skills/acadeck/scripts/diff_deck.py \
    --old work/p08/snap_before.json --new work/p08/snap_after.json \
    --json work/p08/diff.json --md work/p08/diff.md

# 3) 映射回计划：输出"建议改哪几页"，绝不自动改 plan.json
python skills/acadeck/scripts/diff_to_plan.py \
    --diff work/p08/diff.json --plan work/p08/plan.json \
    --md work/p08/to-plan.md
```

| 产物 | 是什么 | 谁来读 |
|---|---|---|
| `work/<p>/snap_before.json` / `snap_after.json` | 两份快照（可入库当基线，不必留旧 pptx） | `diff_deck.py` |
| `work/<p>/diff.json` | 增/删/移/改 + 页级摘要 + 配对方式，给工具 | `diff_to_plan.py` |
| `work/<p>/diff.md` | 同一份差异，git status 风格，给人 | `iterations.md` |
| `work/<p>/to-plan.md` | 要更新的逻辑页、过期 `claim`、每条具体建议 | 主 agent 改 `plan.json` |

**退出码**：`snapshot_deck.py` / `diff_deck.py` → `0` 成功（**有差异也是 0**：这是工具不是闸门）、`2` 输入缺失或读不了；
`diff_to_plan.py` → `0` 映射完成、`1` plan 里没有可映射的物理页（先跑 `plan_from_deck.py`）、`2` 输入缺失。

**配对规则**（git 的"先完全匹配、再相似度、剩下算增删"）：

| 顺序 | 依据 | 什么时候用得上 |
|---|---|---|
| 1 | `by_id` | 正常编辑：`Shape.Id` 不变 |
| 2 | `by_name` | 用户版被 PowerPoint 重存过：id 全变、名字还在 |
| 3 | `by_position` | 名字也被改了：同页 `bbox` 中心最近，且在 `--max-pair-pt`（默认画布对角线 25%）内 |
| — | 都不成立 | 报 `removed` + `added`——"这已不是同一个对象"是诚实的读法 |

页级同理：页按内容相似度（形状名 Jaccard × 0.65 + 文本相似度 × 0.35，阈值 0.5）配对，
所以**移页不会被当成删一页加一页**。机制与 git 的对应关系见 [`19-diff-and-history.md`](19-diff-and-history.md)。

**硬规则**：拿到 `to-plan.md` 后，**只改清单里那几页**（`page_session.py` / `ppt_driver.py` 增量改同一个 `deck.pptx`）；
`diff_to_plan.py` 只给建议，`plan.json` 永远由人改——claim 是故事决策，不是工具能替你决定的。

### 能识别什么

两条路的分工：**`reconcile_deck.py` 管页级（页序、切换、动画、语义指纹），`snapshot_deck.py` + `diff_deck.py` 管元素级。**

快照 diff 的四类（`diff.json` 的键）：

| 类 | 判定依据 | 条目里带的字段 |
|---|---|---|
| `added` / `removed` | 配对不上的元素 | `page`、`shape_id`、`name`、`kind`、`bbox`、`text` |
| `moved` | `bbox` 任一分量变化 ≥ `--move-tol-pt`（默认 0.5pt），含缩放 | `dx_pt/dy_pt/dw_pt/dh_pt`、`from_bbox → to_bbox` |
| `changed` | 文字 / 样式 / 类型 / 名字 | `changes[]`，逐字段 `from → to`（文字给全文） |
| 页级 | 页相似度配对 | `pages[]`：`from_page`、`pair_method`、四类计数 |

`reconcile_deck.py` 的类别（页级、按名字）：

| 类型 | 判定依据 |
|---|---|
| `text_changed` | 同一形状名下 `a:t` 拼接文本不同 |
| `geometry_changed` | `a:xfrm` 的 off/ext 变化超过 `--min-move-pt`（默认 0.5pt） |
| `shape_added` / `shape_removed` | 名字集合差 |
| `transition_changed` | `p:transition` 子元素不同 |
| `animation_changed` | `p:cTn` 节点数不同 |
| `z_order_changed` | 同一组形状顺序不同 |
| `slides_added` / `slides_removed` | 页数变化 |

### 识别不了什么（必须人工确认）

- **图片被替换成另一张**（名字不变 → 只会看作文本/几何未变）。发现可疑就比 `ppt/media/*` 的哈希。
- **SmartArt / 图表内部改动**（那些在别的 part 里）。
- **形状被重命名**：快照 diff 会按位置配上并把新名字报成 `changed`（字段 `name`）；`reconcile_deck.py` 只看名字，会报成 `removed` + `added`。两条路都要人工确认一句"这是同一个对象"。
- **备注/讲稿改动**（本工具只看 slide 正文）。
- **切换与动画**（快照不记这两项；`reconcile_deck.py --fingerprint` 记）。

**硬规则**：`removed` + `added` 数量异常多、或 `diff.md` 里 `by_id` 配对掉到 0 时，先假定"用户重命名了形状 / 用户版被重存过"，再看几何与文本是否成对，不要直接当成删改。

## 4. 拿到 diff 之后怎么做

1. **先落盘**：把 `diff.md` 贴进 `work/<project>/iterations.md`（这是唯一能证明"用户的改动没被丢"的痕迹）。
2. **照清单改计划**：跑 `diff_to_plan.py` 拿 `to-plan.md`，逐条落回 `plan.json`——
   `changed`(text) → 改该元素的 `text`；`moved` → 改 `bbox`（用报告里的 `to_bbox`，单位 pt）；
   `added` → 补 `elements`；`removed` → 删 `elements`；`changed`(style) → 先确认是不是设计规格变了（plan 不记样式）。
3. **claim 过期要当回事**：`to-plan.md` 标了 `claim_at_risk` 的逻辑页，改完 `plan.json` 后跑 `verify_plan.py` 复核这一句话还成不成立。
4. **结构变了才回 S4**：整页增删、换骨架、页序变化（`slides_added` / `slides_removed`）→ 先 `plan_from_deck.py` 把页数对齐，改完 `plan.json` 再回 S6。
5. **不要重新生成**。哪怕用户改得面目全非，也优先"在他的版本上继续改"；只有结构完全崩了才谈重做，且要事先说明"这一版会被替换"。

## 4.5 `plan.json` 与 deck 必须同步

建稿过程中页数加了、计划没回填时，就会是成品 **21 张物理页**、`plan.json` 只有 **14 张**。

后果是**所有按页对齐的校验全部错位**：页码检查把"计划说该有页码"套到了别的页上，产出四条假告警。

**硬规则**：构建结束时 `verify_deck --plan work/<p>/plan.json` 的**页数必须相等**，否则判 `plan-deck-out-of-sync` 阻塞。这条已写进 `verify_deck.py`：数量不一致时直接报阻塞并跳过逐页比对（不产出误导性的逐页结论）。

```bash
python scripts/verify_deck.py work/deck.pptx --plan work/p08/plan.json
# BLOCK plan-deck-out-of-sync: plan.json describes 14 physical slides but the deck has 21
```

### 计划落后于成品时：从成品反推

成品已经跑在计划前面（页被拆了、内容挪了）时，不要手工数页——用反推工具把计划拉回现实：

```bash
python scripts/plan_from_deck.py output/deck.pptx --out work/p08/plan_from_deck.json
```

它按本技能的规则恢复逻辑页：**页码只出现在逻辑页首张**。产出带 `"derived_from_deck": true`，
是**对齐用的**，不是正式计划——正式流程仍是先写 plan 再建稿。

反推同时会报一件更有价值的事：**有多少形状还是 PowerPoint 默认名**（"文本框 4"）。
这些名字承载不了 Morph 连续性，也会让差异报告不可读。实测首次建稿有 **20 个**默认名。
看到这份清单就该按 `02-naming-and-conventions.md` 改名，而不是把 `verify_plan` 的名字检查关掉。

## 4.6 驱动契约有回归测试

`scripts/test_native_contract.py` 把"建稿时最容易踩的五个契约"变成可执行断言（需要本机 PowerPoint）：

| # | 断言 | 为什么必须有 |
|---|---|---|
| 1 | `add_textbox(autofit=False)` 保持给定 400×60 | 默认行为是"随文字调整形状"，只关 AutoSize 不够，框会缩到 18pt 高 → 所有按坐标画的页面悄悄错位 |
| 2 | `EntryEffect.FADE=1793` / `CUT=257` 能落地并写出 `<p:fade/>` / `<p:cut/>` | `3844`（appear）会被静默改写；`3774`（morph）会被拒 |
| 3 | 连续两个会话都能绑定 | 刚退出的实例会在 ROT 里残留，回答 QueryInterface 但首次使用即报错 |
| 4 | `new_presentation` 不依赖 `ActivePresentation` | 多稿并行时会拿错文稿 |
| 5 | 会话结束后租约已释放 | 否则下一个会话会被自己的锁挡住 |

实测：**10/10 通过**。改驱动后先跑它，再跑业务构建。

## 4.7 原地保存：不要先删文件

**实测**：`save()` 若"目标存在就先 `os.remove`"再 `SaveAs`，存回**同一个**已打开的文件时 Windows 直接拒绝——PowerPoint 正持有那个句柄（`WinError 32`）。

正确做法：

| 目标 | 做法 |
|---|---|
| 存回**当前打开的**文件 | `Presentation.Save()` —— 不删、不 SaveAs |
| 另存为**新路径** | 先试删（避免覆盖确认框），删不掉就交给 `SaveAs` 覆盖 |

判断"同一个文件"用 `pres.FullName` 与目标路径做 `normcase` 比较。这条已固化在 `ppt_driver.save()`。

## 5. 这个能改吗

可以，而且是双向的：

- 在 PowerPoint 里改字、挪图、加形状、删页 → `snapshot_deck.py` + `diff_deck.py` 能读出来，`diff_to_plan.py` 指出改哪几页，写回 `plan.json` 后接着改；
- 本技能改出来的东西随时能在 PowerPoint 里继续调，因为**全是原生对象**（文本框、形状、原生公式、原生 3D），不是图片，也不是从 HTML 渲染的贴图。

这就是"原生"的实际收益：**没有中间格式，也就没有编译这一步；谁改都算数。**

## 6. 为什么这条必须在技能里、而不是在文档里

如果只写"建议原生"，执行 agent 仍会图省事去 `md → 生成`。所以：

- `SKILL.md` 把"唯一事实源 / 不重编译 / 不覆盖用户版本"列为**全局硬规则**；
- S6 的完成判据里要求"同一个 `deck.pptx` 增量改，不新建"；
- 回灌环有专门的命令与产物（`snap_before/after.json`、`diff.json`、`diff.md`、`to-plan.md`），不是"心里记着"。
