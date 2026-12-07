> **状态（2026-12-06）**：本文的协议**已落地**，离线可跑（不开 PowerPoint、不改 deck）。
>
> | 命令 | 产物 |
> |---|---|
> | `python scripts/snapshot_deck.py --deck <pptx> --out <snap.json>` | 逐页逐元素的快照（id/名字/类型/bbox(pt)/文字 sha1/样式 sha1） |
> | `python scripts/diff_deck.py --old <a.json> --new <b.json> --json <d.json> --md <d.md>` | 增 / 删 / 移 / 改四类 + 配对方式（`by_id`/`by_name`/`by_position`） |
> | `python scripts/diff_to_plan.py --diff <d.json> --plan <plan.json>` | 映射到逻辑页、标出可能过期的 `claim`（**不改** `plan.json`） |
>
> S6.5 的三步用法与退出码见 [`18-native-roundtrip.md`](18-native-roundtrip.md) §3。
> `reconcile_deck.py` 仍保留：它做**页级**对账（页序、整页相似度、切换/动画、语义指纹），
> 与本文的元素级快照 diff 互补。

# git 怎么做差异，以及 deck 为什么照抄它

> 问题：git 提交时能显示"A 文件 → B 文件 / C 修改 / D 删除"，背后怎么实现？
> 本文先讲清 git 的机制，再说明 acadeck 的页面差异为什么是同一套模型（以及哪里必须不同）。

---

## 1. git 不存"差异"，只存"快照"

这是理解一切的前提。很多人以为 git 每次提交记录"改了哪几行"——**不是**。

git 的对象库只有四种东西，全部**按内容寻址**（SHA-1，新仓库可用 SHA-256）：

| 对象 | 内容 | 类比 |
|---|---|---|
| **blob** | 一个文件的完整字节 | 一页幻灯片 |
| **tree** | 目录：名字 → 子 tree/blob 的哈希 | 页序 + 页集合 |
| **commit** | 指向一个 tree + 父 commit + 作者/信息 | 一次交付版本 |
| **tag** | 指向某个对象的带注释引用 | 打标签的里程碑 |

关键点：

1. **哈希就是身份**。同样的内容在任何地方、任何时间，哈希都相同；内容变一个字节，哈希全变。
2. **commit 存的是整棵 tree**，不是增量。所谓"差异"是**事后算出来的**：拿两个 tree 逐项比。
3. **相同内容只存一份**。因为按哈希寻址，两个 commit 里没变的文件指向同一个 blob，所以"快照"并不比"增量"占空间。

```
commit C2 ──▶ tree T2 ──▶ blob(hash A)  ← 与 T1 共用，没变
                     └──▶ blob(hash B)  ← 新内容
commit C1 ──▶ tree T1 ──▶ blob(hash A)
                     └──▶ blob(hash C)  ← 被删掉，只是 T2 不再引用
```

## 2. `git status` 为什么快

三棵树：`HEAD`（上次提交）、**index**（暂存区）、**working tree**（磁盘）。

- 逐文件比较**内容哈希**会慢，所以 git 先看 **stat 信息**（mtime、大小、inode）：没变的直接跳过，只有 stat 变了才重新算哈希。
- 所以"改一下又改回去"有时仍显示 modified——stat 变了，而 `git add` 之后内容哈希相同，又变回干净。

## 3. "A 文件 → B 文件"：git **不记录重命名**

这是最容易误解的一点：**git 里根本没有"重命名"这个操作**。`mv A B` 对 git 来说就是"删了 A、加了 B"。

`git diff` / `git status` 显示成 `A → B`，是**渲染时猜的**：

1. 先找**完全相同的 blob**（哈希相等）→ 直接判定 rename，100% 相似。
2. 没有完全相同的，就在"删除集合"和"新增集合"之间做**相似度配对**：
   - 默认阈值 **50%**（`-M50%`，可用 `--find-renames=40%` 调整）；
   - 相似度来自行级指纹（git 内部的 diffcore：先按行做哈希，再比较相同行的比例）；
   - 只对"可能相关"的候选配对（同样大小量级、同样路径前缀优先），避免 O(n²) 爆炸。
3. `-C` 还能识别"复制"（新文件与某个旧文件高度相似但旧的还在）。

所以：

| 你看到的 | 实际存的 |
|---|---|
| `R  A → B` | 删除 `A` + 新增 `B`（内容相似） |
| `M  C` | 同名路径，内容哈希不同 |
| `A  D` | tree 里多了一个条目 |
| `D  E` | tree 里少了一个条目 |

`git log --follow B` 能追到 `A` 的历史，也是靠同样的相似度回溯。

## 4. acadeck 为什么用同一套

页面就是文件的同构物：

| git | deck | 说明 |
|---|---|---|
| blob | 一页的 XML | 内容 |
| tree | `p:sldIdLst` 的顺序 | **页序**，移动页只改这里 |
| commit | 一次交付的 `deck.pptx` | 快照 |
| `R` 相似度配对 | 幻灯片相似度配对 | 形状名 Jaccard × 0.65 + 文本相似度 × 0.35 |
| `M` | 同页内对象增删改 | 形状级 diff |

`reconcile_deck.py` 的输出就是 git 风格：

```
    第 1 页  「测量段长度对条纹分辨率的影响」  未变
 R  原第 8 页 → 现第 7 页  「条纹密度提高…」  相似度 1.00
 R  原第 9 页 → 现第 8 页  「谢谢大家」  相似度 1.00
 D  原第 7 页  「同一目标，左栏用几何换，右栏用钱换」
```

`R` 后面那个相似度就是 git `-M` 阈值判定的等价物；`D`/`A` 会带上能认出"是哪一页"的标签（最长的一段像人话的文本），而不是只给编号。

而**元素级**的 `M` 由快照 diff 给（本文 §7 是三条命令）：

```bash
python scripts/snapshot_deck.py --deck work/deck.pptx --out work/p08/snap_after.json
python scripts/diff_deck.py --old work/p08/snap_before.json --new work/p08/snap_after.json
```

它把 git 的三条判定原封不动地搬到形状上：

| 顺序 | 依据 | 什么时候用得上 |
|---|---|---|
| 1 | **`by_id`** | 正常编辑：`Shape.Id` 不变 |
| 2 | **`by_name`** | 用户版被 PowerPoint 重存过：id 全变、名字还在 |
| 3 | **`by_position`** | 名字也被改了（重命名、默认名），退到"同页 + bbox 中心最近" |
| — | 都不成立 | 报 `removed` + `added`：这已经不是同一个对象了，这是诚实的读法 |

也就是说：**"重命名"同样不被记录，只是比较时按 id → 名字 → 位置猜出来的**——和 git 猜 rename 是同一件事。

## 5. 哪里**必须**和 git 不一样

### 5.1 身份不能用字节哈希

git 可以用 blob 哈希当身份，因为它存的就是字节。**PowerPoint 不行**：每次 `SaveAs` 都会重排 id、时间戳、版式顺序，两次内容相同的构建，包内有 **22/53** 个 part 字节不同（实测）。

所以身份用**语义指纹**：形状名 + 类型 + 几何 + 文本 + 切换 + 动画节点数，按页哈希。

```bash
python scripts/reconcile_deck.py a.pptx b.pptx --fingerprint
# 9/9 slides semantically identical
```

快照把同一件事下沉到**元素**：每个元素两枚 sha1——`text_hash` = sha1(归一化文字)，
`style_hash` = sha1(字号/粗体/斜体/颜色/填充/线宽/线色，按键名排序)。两枚都在 JSON 里，
并被 `diff_deck.py` 用来判"改没改"。用 sha1 而不是 Python 的 `hash()`：后者每个进程都加盐，
两次运行的指纹不可比——那种"指纹"比没有还坏。

### 5.2 顺序是一等公民

git 里目录顺序不重要；deck 里**页序就是内容**。而 PowerPoint 的"移动页"只改 `sldIdLst`，**文件名一个都不变**。

按 `slideN.xml` 的文件名读取会出事：

- 移页 → 完全看不见（每页都"没变"）；
- 删页 → 被"数量兜底"吞掉（退化成按文件名读）。

**正确做法**：严格按 `presentation.xml` 的 `sldIdLst` + rels 解析顺序；即使它比 slide part 数量少（删页留下孤儿 part），也以 `sldIdLst` 为准。

### 5.3 没有"暂存区"

git 有 index 让你挑选要提交什么；deck 没有中间态。所以模型简化成两棵树：**上次交付版** vs **改过的工作副本**。

## 6. 落地纪律

1. **每轮修改前先对账**（S6.5，见 §7 与 [`18-native-roundtrip.md`](18-native-roundtrip.md) §3）。
2. **把结果贴进 `iterations.md`**：这就是 deck 的 commit log，唯一能证明"用户的改动没被丢"。
3. **按 diff 改计划**，不重新生成（见 `18-native-roundtrip.md`）。
4. 判定顺序照抄 git：**先完全匹配 → 再相似度配对 → 剩下的才算增删**。不要把"移页"当"删+建"，那会让后续所有页码与引用错位。

---

## 7. 落地：S6.5 的三条命令

```bash
# ① 快照（离线读 XML：不开 PowerPoint，不写 deck）
python scripts/snapshot_deck.py --deck work/last_delivered.pptx --out work/p08/snap_before.json
python scripts/snapshot_deck.py --deck work/deck.pptx            --out work/p08/snap_after.json

# ② 差异（四类 + 配对方式；json 给工具，md 给人）
python scripts/diff_deck.py --old work/p08/snap_before.json --new work/p08/snap_after.json \
    --json work/p08/diff.json --md work/p08/diff.md

# ③ 映射回计划（只输出建议，绝不写 plan.json）
python scripts/diff_to_plan.py --diff work/p08/diff.json --plan work/p08/plan.json \
    --md work/p08/to-plan.md
```

**产物**：`snap_before.json` / `snap_after.json`（快照）、`diff.json` + `diff.md`（差异）、
`to-plan.md`（建议改哪几页）。

**退出码**：`snapshot_deck` 与 `diff_deck` 用 `0`（成功）/ `2`（输入读不了）——
**有差异也是 0**，它是工具不是闸门；`diff_to_plan` 用 `0`（映射完成）/ `1`（plan 无可用逻辑页）/ `2`（输入读不了）。

README 级的一行摘要（`diff_deck.py` 的 stdout）：

```
 M  现第 1 页  「段长减半，条纹数真的翻倍吗」  改动 1
 M  现第 2 页  「条纹间距与测量段长度成反比」  移动 1
before.json → after.json: 新增 0 / 删除 0 / 移动 1 / 改动 1；2 页受影响
```

**看得见 / 看不见**（快照这条路）：

| 看得见 | 看不见（要别的工具） |
|---|---|
| 元素的增 / 删 / 移（含缩放，容差 0.5pt）/ 改字 / 改样式 / 改类型 / 改名 | 切换与动画（`reconcile_deck.py --fingerprint`） |
| 页序变化（页按相似度配对，报 `原第 N 页 → 现第 M 页`） | 图片**换了内容**但名字与几何没变（比 `ppt/media/*` 哈希） |
| 整页增删（`slides_added` / `slides_removed`） | SmartArt / 图表内部改动（在别的 part 里）、备注与讲稿 |
| 配对方式本身（`by_id` / `by_name` / `by_position`） | 元素**内部**子形状（组内元素在组坐标系里，不单独报） |

**硬规则**：`by_id` 计数突然掉到 0、`by_name` 或 `by_position` 占满全场时，先假定"用户版被重存过或形状被重命名"，再看几何与文本是否成对，不要直接当成删改。

---

## 附：一句话回答"git 背后怎么实现的"

**它把每个版本整棵目录的内容按哈希存成对象；"差异"是两个树之间的比较，而"重命名"从来不被记录，只是比较时按内容相似度（默认 50%）猜出来的。**
