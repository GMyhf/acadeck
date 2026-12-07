# 04b · 模板骨架端到端实测（Template E2E）

> 本轮把 [04-templates-and-compatibility.md](04-templates-and-compatibility.md) 里**已核实可交付**的学术模板真正接进技能：
> 一条命令拿到 **可编辑、16:9、0 页**的空白骨架，且母版/版式与版式装饰都还在原位。
>
> - 代码：[`skills/acadeck/scripts/template_flow.py`](../skills/acadeck/scripts/template_flow.py)
> - 资产：[`skills/acadeck/assets/templates/`](../skills/acadeck/assets/templates/)（5 个模板 + 元数据 + `ATTRIBUTION.md`）
> - 流程：[`skills/acadeck/references/16-template-intake.md`](../skills/acadeck/references/16-template-intake.md)
> - 产物与渲染图：`.recon/templates/e2e/<short>/`（`.recon/` 按 `.gitignore` 不入库）

## 0. 一句话结论

| 问题 | 实测答案 |
|---|---|
| 入库几个 | **5 个**（3×CC BY 4.0 + 2×MIT）；`academic-ppt-template` 判为空壳不入库 |
| `open_skeleton` 能否把非 16:9 归一 | **能**。CUHK `5.042×3.785 in (363×272.5 pt)` → `13.333×7.5 in (960×540 pt)`，`sx=2.6446 / sy=1.9817`，39 个母版/版式形状全部重写到 `σ×原值`，关档重开后逐个数一致 |
| 版式真正可用（占位符>0） | **5/5 模板都至少有一个**；其中 **4/5** 有"标题+正文"的横向内容版式，`scholar` 只有竖排 + 空白（0 个横向内容版式） |
| 最麻烦的一步 | **页尺寸归一**。不是"设个 PageSetup 再乘系数"那么简单：PowerPoint 会自己按 Maximize 拉伸、把 `spAutoFit` 空占位符高度压成一行、字号却不动；而"删掉最后一页"会让它**顺手裁掉未使用的母版与版式**（scholar 2 母版/7 版式 → 1/3，唯一带标题正文的版式被裁）。见 §4、§6 |

环境：Microsoft PowerPoint `16.0.14326.20454`（M365）· python 3.13.9 · python-pptx 1.0.2 · Windows 11。
全程**单进程顺序**跑（一个 COM 客户端）。矩阵单跑 **82.5 s**；末次复跑 **174 s**——机器上另有会话在用 PowerPoint，单步耗时被拖长（CUHK `open_skeleton` 5.0 s → 21.8 s），**功能结果完全一致**。结束 `quit()` 报告 `leaked=[]`，无孤儿 `POWERPNT.EXE`，未触碰用户的 WPS（`wpp.exe` 全程同一个 PID）。

---

## 1. 交付矩阵（5 模板 × 17/16 步）

`run_e2e.py` 对每个模板按同一顺序跑：`open_skeleton → list_usable_layouts → add_blank_pages(3) → clone_page → move_page → delete_page → swap_pages → save`，再**关档重开**做三重读回（PowerPoint / python-pptx / `verify_deck.py`）。

| # | 模板（`assets/templates/`） | 原页尺寸 | 母版/版式 | 可用版式(ph>0) | 横向内容版式 | 剥离示例页 | 重写形状 | 骨架 | 步骤 | 结果 |
|---|---|---|---|---|---|---|---|---|---|---|
| 1 | `cuhk-psychology-4x3.pptx` | 5.042×3.785 in | 1 / 5 | **5** | 3（title/content/two-col）+ 仅标题 | 13 | 39（修正 28） | 178 KB | 17 | ✅ |
| 2 | `ppttemplate-minimal-green-16x9.pptx` | 13.333×7.5 in | 1 / 11 | **11** | 8 | 10 | 0（已是 16:9） | 1521 KB | 16 | ✅ |
| 3 | `ppttemplate-biology-lab-16x9.pptx` | 13.333×7.5 in | 1 / 11 | **11** | 8 | 15 | 0 | 3469 KB | 16 | ✅ |
| 4 | `ppttemplate-earthy-thesis-16x9.pptx` | 13.333×7.5 in | 1 / 11 | **11** | 8 | 15 | 0 | 3280 KB | 16 | ✅ |
| 5 | `scholar-cn-reference-16x9.pptx` | 13.333×7.5 in | 2 / 7 | **3** | **0**（1 竖排 + 2 空白） | 5 | 0 | 9956 KB | 16 | ✅ |

逐步结果（✓=通过，括号内为耗时；完整 JSON 见 `.recon/templates/e2e/results.json`）：

| 步骤 | cuhk | minimal-green | biology | earthy | scholar |
|---|---|---|---|---|---|
| `open_skeleton` | ✓ 5.04s | ✓ 4.19s | ✓ 3.03s | ✓ 3.38s | ✓ 1.50s |
| `list_usable_layouts` | ✓ 0.11s | ✓ 0.75s | ✓ 0.55s | ✓ 0.54s | ✓ 0.15s |
| `add_blank_pages(3)` | ✓ 0.39s | ✓ 2.44s | ✓ 1.97s | ✓ 2.02s | ✓ 0.46s |
| `clone_page(1)` | ✓ 0.02s | ✓ 0.04s | ✓ 0.05s | ✓ 0.06s | ✓ 0.04s |
| `move_page(2→4)` | ✓ 0.01s | ✓ 0.02s | ✓ 0.02s | ✓ 0.02s | ✓ 0.01s |
| `delete_page(3)` | ✓ 0.01s | ✓ 0.03s | ✓ 0.04s | ✓ 0.03s | ✓ 0.02s |
| `swap_pages(1↔2)` | ✓ 0.02s | ✓ 0.04s | ✓ 0.04s | ✓ 0.04s | ✓ 0.04s |
| `save` | ✓ 0.02s | ✓ 0.05s | ✓ 0.05s | ✓ 0.05s | ✓ 0.04s |
| 关档重开（PowerPoint） | ✓ | ✓ | ✓ | ✓ | ✓ |
| python-pptx 复读（骨架+flow） | ✓ | ✓ | ✓ | ✓ | ✓ |
| coverage 1 页/版式 + 渲染 | ✓ | ✓ | ✓ | ✓ | ✓ |
| `verify_deck.py`（flow） | ✓ exit 0 | ✓ 0 | ✓ 0 | ✓ 0 | ✓ 0 |
| `verify_deck.py`（coverage） | ✓ exit 0 | ✓ 0 | ✓ 0 | ✓ 0 | ✓ 0 |
| `open_skeleton(fit=uniform)` 对照 | ✓ 6.15s | — | — | — | — |

> 步骤数 17 vs 16：CUHK 多一步 `fit="uniform"` 对照（见 §3 图 3）。
> 表内耗时取自"独占机器"的那次运行；并行使用 PowerPoint 时单步会变慢数倍（见 §0），结果不受影响。
> 骨架体积是"含示例页媒体"的近似值（每次另存有几十 KB 浮动）；PowerPoint 下次保存会顺手清掉不再被引用的媒体：`flow.pptx` 只有 33–172 KB。

---

## 2. `open_skeleton` 实际做了什么（五步）

```
open(template) ──▶ 快照（母版+版式的 frame / 字号）
              ──▶ 设 PageSetup（PowerPoint 自己按 Maximize 拉伸）
              ──▶ 字号 ×min(sx,sy)（只写"能落地"的地方）
              ──▶ 按快照把每个形状写成 σ×原值（绝对坐标，最后写）
              ──▶ SaveAs ──▶ 从包里剥掉 slide part ──▶ 重开复读
```

返回 `Skeleton`（`pres` + 测量事实），可继续 `list_usable_layouts` / `add_blank_pages` / `save()`。

### 2.1 页尺寸归一（CUHK 实录）

```
模板 cuhk-psychology-4x3.pptx: 原始画布 5.042×3.785 in (363.0×272.5 pt, 比例 1.3321)
快照：1 母版 / 5 版式，39 个形状，5 档母版字号 + 28 处显式 run 字号
画布 363.0×272.5 → 960×540 pt（13.333×7.500 in），sx=2.6446 sy=1.9817（stretch）
字号 ×1.9817（min(sx,sy)）：母版默认文本样式 5 档 + 版式占位符/带字 run 28 处
重写 39 个母版/版式形状的绝对坐标（σ*原值），在字号之后写；其中 28 个同时修正了
  PowerPoint 自动 Maximize 的偏差（spAutoFit 空占位符被压成一行）
先带示例页另存 → …cuhk-skeleton-16x9.pptx（171831 字节）
剥离示例页 13 张（原 13 张，包内去掉 20 个 part，母版/版式一个不动）→ 171831 字节；再开档复读
关档重开后复读：所有 frame 与字号都等于 σ*原值
关档重开后复读：PageSetup=960.0×540.0 pt，Slides=0，母版 1 / 版式 5 未丢
6 个母版/版式的装饰包围盒全部落在 960x540pt 画布内（含全出血背景）
```

对应 OOXML：`<p:sldSz cx="12192000" cy="6858000"/>`（=13.333×7.5 in），包内 `ppt/slides/` 为空；
版式 2 的紫色顶带 `<a:ext cx="12186962" cy="743684"/>`（363.0pt → 959.6pt，满幅）；版式标题 12pt→`sz="2380"`、正文/日期 18pt→`sz="3570"`、页码 8pt→`sz="1590"`。

### 2.2 三种 `fit`

| `fit` | 语义 | 结果 |
|---|---|---|
| `stretch`（默认） | 逐轴独立映射（= PowerPoint 自己的 Maximize） | 相对位置完全保留：顶带仍满出血（`L=0 W=13.328 in`）、右校徽右缘 `13.327 in`（画布 13.333，**未越界**）；代价是图片横向被拉宽 33%（1.332→1.778），盾形变扁 |
| `uniform` | 单一比例 + 居中 | 形状不变形（`sx=sy=1.9817`），但左右各留 1.67 in 白边（顶带变成 `L=1.671 W=9.987 in` 的居中条） |
| `none` | 只改画布 | 形状停在原 pt 坐标（几乎不要用） |

**和 [04-templates-and-compatibility.md](04-templates-and-compatibility.md) §8 判据的关系**：机制上的默认值是 `stretch`（= PowerPoint 的 Maximize，铺满画布）；
但**模板带校徽/印章/圆形 logo 时应当显式传 `fit="uniform"`**——"变形"比"留白"更难接受，这条两边一致。
本轮 CUHK 的两种结果都有实拍（上图 2/图 3），可以按交付要求二选一。
注意"校徽贴边"不是归一造成的：模板图片本身就在边缘做了裁切（BEFORE 4:3 图里同样被裁）。

### 2.3 已经 16:9 的模板：不动

`ppttemplate-*` 与 `scholar` 的 `sx=sy=1.0000`（`|σ-1| < 1e-3`），因此**不写任何 frame、不写任何字号**，只剥离示例页。骨架与模板的几何完全一致——这样"选模板"和"归一"不会互相污染。

---

## 3. 视觉验证：装饰形状真的没跑位

CUHK 是唯一有版式装饰的模板（母版 2 枚校徽水印；版式 1/2/4 再叠一条紫色顶带 + 2 校徽）。同一版式（"Title and Content"）在原 4:3 与归一到 16:9 后各渲染一张：

对比图（4:3 原始 vs 16:9 归一 vs uniform vs 占位符框）在本地 `.recon/templates/e2e/cuhk/render/compare-4x3-to-16x9.png`，`.recon/` 不入库。

- 图 1（BEFORE 4:3，968×727）：顶带高 `78/727 = 10.7%`，左右校徽被边缘裁切（模板图片本身就是裁好的）。
- 图 2（AFTER stretch，1280×720）：顶带 `58.6/540 = 10.9%`，**满幅**；两枚校徽仍分别贴左/右边缘；与 BEFORE 的相对位置一致。校徽比原来宽 33%（`sx/sy`），这是 stretch 的已知代价。
- 图 3（AFTER uniform）：顶带居中、左右各留白 1.67 in；校徽不变形。
- 图 4（诊断叠加）：把该版式页两个占位符的框画出来——标题框 `25.5,11.8 / 227.7×32.4 pt` 落在紫带内（标题原本就是白字配紫带），正文框 `72.3,140.0 / 391.4×140.6 pt` 在版面中部偏左。

补充渲染：每个模板的每个可用版式各出 1 页（`coverage`），逐页 PNG 在
`.recon/templates/e2e/<short>/render/coverage-NN.png`（cuhk 5 张 / minimal-green 11 / biology 11 / earthy 11 / scholar 3），
flow 页在 `flow-NN.png`。

**版式装饰统计（python-pptx 复读，非 XML 猜）**

| 模板 | 母版装饰 | 版式装饰 | 按版式建页看到的底 |
|---|---|---|---|
| cuhk | 2（校徽水印） | 版式 1/2/4 各有"校徽×2 + 紫带"；版式 3/5 无 | 紫带 + 校徽（如右图） |
| minimal-green / biology / earthy | **0**（母版 5 个形状全是占位符） | **0** | **纯白底页**（`coverage-02.png` 只有 1 KB） |
| scholar | 母版 1：0；母版 2：1 个组合 | 0 | 白底 |

> 这与 `_index.json` 里"正文页自带栏线"的说法不符：实测这三个 `ppttemplate` 模板的**版式上没有任何装饰形状**，观感全在示例页自己的形状/图片上。所以"按版式建空页"得到的就是干净白页；想要观感只能用 `clone_page` 复制示例页再改字。这条已写进 `references/16-template-intake.md` §1。

---

## 4. 失败 → 报错原文 → 是否修复（按发生顺序）

| # | 哪一步 | 报错原文（节选） | 根因（实测） | 修复 |
|---|---|---|---|---|
| F1 | `open_skeleton` 首次跑 CUHK | `ComError: 12 of 39 frames are not at the scaled position: master[1].shape[6]/Holder 5: want (48.0,502.2,220.8,27.0) got (48.0,502.2,220.8,43.3); master[1].shape[7]/Holder 6: want (…,26.4) got (…,19.3); (+7 more)` | 我先写字号、后写坐标；字号一变大，`spAutoFit` 占位符立刻按文字重算高度（27.0pt → 43.3pt），把刚写的框覆盖掉 | ✅ 改为**先字号、后 frame**，并在 `_apply_frames` 的 docstring 里写死这一顺序约束 |
| F2 | 字号持久化排查 | 写 `TextStyles(2).L1 = 99` 读回 99，存盘重开变回 **44**；`TextStyles(1)` 写的 11 却留住了 | PowerPoint 对 `SlideMaster.TextStyles(2)/(3)`（title/body）的写入**接受、读回正确、保存即丢**；只有 `TextStyles(1)`（= `presentation.xml` 的 `defaultTextStyle`）会落地。空**母版**占位符同理 | ✅ 只写能落地的：版式占位符（含空占位符，落成该占位符的 `<a:lstStyle>`）、带字 run、`TextStyles(1)`；并新增"**关档重开后复读**"作为唯一可信校验（内存读回不再当证据） |
| F3 | scholar `open_skeleton` 复读校验 | `ComError: masters/layouts changed across save: 2/7 -> 1/3` | 删掉**最后一页**的瞬间，PowerPoint 会把"未使用"的母版/版式一起裁掉（scholar 唯一带标题+正文的竖排版式被裁），且存活集合随**删除顺序**变化（正序剩下"空白"、倒序剩下"竖排标题与文本"） | ✅ 不再用 `Slide.Delete()` 清页；改为**保存后从包里剥掉 slide part**（`_strip_slides_from_package`）。实测：剥完重开 2 母版/7 版式全在，PowerPoint 自己再另存也保持 |
| F4 | 全矩阵重跑（与另一会话并行） | `ComError: open: com_error HRESULT=0x80010108 (-2147417848) 被调用的对象已与其客户端断开连接。` | 我借用了对方正在用的 POWERPNT.EXE（COM 只能有一个自动化服务器）；对方 `Quit` 后我的 Dispatch 立刻失效 | ✅ e2e 增加断连重试（最多 3 次，先 `close_session()` 再重绑）；本次运行前收到 `waiting: PowerPoint is leased by 'session-…' for 112s (timeout 600s)`，租约排队本身工作正常 |
| F5 | 对"已打开的文件"再跑 `open_skeleton` | `ComError: save(…): com_error HRESULT=0x80020009 (-2147352567) Microsoft PowerPoint [DISP_E_EXCEPTION]` | 同一 PowerPoint 里再次打开同一文件 → 只读实例，`SaveAs` 被拒，报错毫无指向性 | ✅ 开档后检查 `Presentation.ReadOnly`，直接抛可读的 `ComError: PowerPoint opened … read-only -- it is probably already open in this PowerPoint instance…` |
| F6 | `verify_deck.py` 校验 0 页骨架 | `ERROR: no slides found; is this a .pptx?`（exit 1） | 校验器假定至少 1 页；骨架按设计就是 0 页 | ✅ 不是缺陷：0 页骨架用 **COM 重开复读 + python-pptx** 校验，`verify_deck` 只用于 flow/coverage（exit 0）。已写进报告与 ref 16 |
| F7 | 负向测试脚本自身 | `TypeError: 'tuple' object is not callable` | `Skeleton.page_size_pt` 是 property，测试代码写成了调用 | ✅ 测试改为属性访问；`negative_tests.py` 21/21 通过 |

负向测试（`negative_tests.py`，21 项）确认**每个方法失败都抛 `ComError`**，例如：

```
PASS bad size spec: ComError(cannot parse size 'banana'; use '16:9', '4:3' or '<w>x<h>' …)
PASS out_path == template_path: ComError(out_path must differ from template_path; the delivered template is never modified)
PASS count=0: ComError(count must be an int >= 1, got 0)
PASS unknown layout: ComError(layout 'No Such Layout' not found; available: 1:'Title Slide', 2:'Title and Content', …)
PASS duplicate layout name '空白': ComError(layout name '空白' is ambiguous: 4:'空白', 7:'空白')
PASS clone index 99: ComError(index 99 out of range 1..2)
PASS delete index 0: ComError(index 0 out of range 1..2)
PASS swap 1<->1: ComError(swap_pages(a=1, b=1): need two different positions)
PASS add_blank_pages on a raw COM Presentation: ComError(add_blank_pages: the deck is not bound to a PowerPointDriver …)
```

---

## 5. 读回证据（不是"看 XML 觉得对"）

### 5.1 页尺寸 / 母版 / 版式

| 模板 | 骨架 `sldSz` | 骨架页数 | 母版/版式（骨架） | flow 页数 | 骨架版式是否越界 |
|---|---|---|---|---|---|
| cuhk | 12192000×6858000 EMU = 13.3333×7.5 in | 0 | 1 / 5 | 3 | 否（`layouts_outside_canvas={}`） |
| minimal-green | 同上 | 0 | 1 / 11 | 3 | 否 |
| biology | 同上 | 0 | 1 / 11 | 3 | 否 |
| earthy | 同上 | 0 | 1 / 11 | 3 | 否 |
| scholar | 同上 | 0 | **2 / 7**（剥页不裁母版） | 3 | 否 |

### 5.2 页面操作（SlideID 置换，`*_check.matches_expected`）

以 CUHK 为例（4 页：256/259/257/258，`add 3` 后 clone 第 1 页得到 259）：

```
move_page(2→4)  before [256,259,257,258] → after [256,257,258,259]   ✅ 与期望置换一致
delete_page(3)  删掉 SlideID 258，4 → 3 页                            ✅
swap_pages(1↔2) before [256,257,259] → after [257,256,259]            ✅
```

`clone_page` 的"对象 + 动画一起走"也做了对照：克隆页 `shapes=2`、`TimeLine.MainSequence.Count=1`、`SlideShowTransition.EntryEffect=3954`（Morph），与源页完全一致（scholar 的页是 0 形状空白页，动画计数 0/0，同样一致）。

### 5.3 `verify_deck.py`

- `flow.pptx`：`3 slides | 0 block, 1 warn`（唯一 warn 是 `p.1 no-transition`，因为只有第 2 页设了 Morph）→ **exit 0**。
- `coverage.pptx`：`0 block, N warn`（每页 no-transition）→ **exit 0**。
- `skeleton.pptx`：`ERROR: no slides found`（exit 1），见 F6——0 页骨架不适用该工具。

---

## 6. 算法层面必须记住的三条（都来自实测）

1. **改 `PageSetup` = 让 PowerPoint 自己做 Maximize**：它会 `x*sx`、`y*sy` 地拉伸母版/版式/页面上的所有形状，但**不动字号**。
2. **`spAutoFit` 的空占位符会被顺手压平**：这套模板每个占位符都是 `TextFrame.AutoSize=1`，改页尺寸后正文框 `140.6pt → 21.81pt`（一行）。所以必须在改尺寸**前**快照、改完**后**写回绝对坐标；而且要在字号之后写（F1）。
3. **删最后一页 = 裁母版/版式**：`Slide.Delete()` 让 deck 变 0 页时，PowerPoint 立刻裁掉"未使用"的母版与版式。0 页骨架只能靠"保存后剥 part"得到（F3）。

---

## 7. 模板自身的已知缺陷（交付时要注意）

| 模板 | 缺陷 | 处置 |
|---|---|---|
| `cuhk-psychology-4x3` | ① 5.042×3.785 in，非 16:9，直接用必溢出；② 校徽水印（母版 2 枚 + 版式 3 个）属机构标识；③ 紫色顶带只画在版式 1/2/4 上（版式 3/5 出来的页没有顶带）；④ 示例页 `showMasterSp="0"`，所以**原示例页看不到装饰**，而按版式新建的页会显示；⑤ 标题占位符是 **12pt 白字**（配紫带），字号按比例放大后也只有 23.8pt；⑥ 版式名是 `Holder 2/3` | ① `open_skeleton` 归一；② 交付前删/换校徽；③ 内容页优先用版式 1/2/4；④ 报给作者知情；⑤ 填字时显式给字号/颜色；⑥ 用 `index` 或 `list_usable_layouts` 的 kind 选 |
| `ppttemplate-*`（3 个） | ① 母版/版式 **0 装饰**，按版式建页 = 纯白页；② 观感全在示例页的形状/图片上（15 张 jpg 等）；③ 骨架剥页后媒体仍留在包里（biology 3.4 MB / earthy 3.3 MB），PowerPoint 下次保存会自动清掉（实测 flow 只剩 32 KB） | ① 要观感就 `clone_page` 复制示例页再改字；② 交付件里保留 CC BY 署名 |
| `scholar-cn-reference-16x9` | ① 7 版式只有 3 个有占位符，其中 2 个是"空白"、1 个是竖排——**没有横向内容版式**；② 两个母版里各有一个"标题幻灯片/标题和内容"是 0 占位符；③ 版式**同名重复**（"空白"×2），按名字建页会 `ambiguous` | ① 只适合"整页复用"或当视觉参考；`add_blank_pages` 用 **index**（如 4 / 7）；② 名字不可信，看 `placeholder_count`；③ 见左 |

许可与署名：见 `assets/templates/ATTRIBUTION.md`。CC BY 的 3 个必须带 `Templates by ppttemplate.ai (CC BY 4.0)`；MIT 的 2 个保留版权声明即可（CUHK 的 README 另有 "academic/personal use only"，按最保守解释只用于学术/个人）。

---

## 8. 复现

```bash
cd .recon/templates/e2e

# 全矩阵（5 模板，单进程顺序；独占机器约 83 s，有并行会话时 2-3 min）
ACADECK_LEASE_TIMEOUT=900 ACADECK_WATCHDOG_S=2400 python run_e2e.py

# 单个模板
ACADECK_LEASE_TIMEOUT=900 python run_e2e.py --only cuhk

# 负向测试（21 项，全部应抛 ComError）
ACADECK_LEASE_TIMEOUT=900 python negative_tests.py

# 一条命令拿骨架（技能里的正式入口）
python ../../../skills/acadeck/scripts/template_flow.py skeleton \
  ../../../skills/acadeck/assets/templates/cuhk-psychology-4x3.pptx \
  --out /tmp/cuhk-16x9.pptx
```

产物结构：

```
.recon/templates/e2e/
├── run_e2e.py  negative_tests.py  results.json  negative-tests.json  run.log
├── cuhk/      cuhk-skeleton-16x9.pptx  cuhk-flow.pptx  cuhk-coverage.pptx
│              cuhk-skeleton-uniform.pptx  cuhk-uniform-coverage.pptx  result.json
│              render/{before-4x3-layout2,before-4x3-slide1,coverage-01..05,
│                      flow-01..03,uniform-01,annotated-layout2,compare-4x3-to-16x9}.png
├── minimal-green/ …（11 张 coverage 渲染）
├── biology/      …（11）
├── earthy/       …（11）
└── scholar/      …（3）
```

## 9. 未做 / 边界

- 脚本**只建空页**，不填内容、不做版式设计；填字仍走 `ppt_driver.fill_placeholder`（见 ref 16 §5）。
- `html`/`png` 渲染是 PowerPoint `Slide.Export`，只用于验收；骨架本身不含这些图。
- 未改 `ppt_driver.py`、`SKILL.md`、`references/` 其它文件；页面操作复用 `deck_ops.py`，本模块只做再导出 + `SlideID` 校验。
- 0 页骨架在 `verify_deck.py` 下不可校验（F6）；若流水线要求必须过 `verify_deck`，先 `add_blank_pages` 再校验。
