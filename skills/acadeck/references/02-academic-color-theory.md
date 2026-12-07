# 学术报告 / CUPT 答辩 配色规范（执行版）

> 面向：生成 PPTX 的执行 agent 与人工修改者。
> 目标：把"AI 味"从配色层面去掉——**平和、略渐变、清晰**，主次分明。
> 配套数据：[palettes.json](../data/palettes.json)（机器读）· 校验脚本：[check_palettes.py](../scripts/check_palettes.py)
> 版式与模板来源见：[01-color-and-templates.md](01-color-and-templates.md)

---

## 0. 给执行 agent 的 5 条硬约束

1. **只能用 `palettes.json` 里的 hex**。不要凭空产生颜色；需要浅色时用 `mix(role, paper, t)` 按比例混合，不要取色器"目测"。
2. **正文文字对比度 ≥ 4.5:1，标题 ≥ 3:1，图形元素 ≥ 3:1**。这三个数是 WCAG 的阈值，不是审美偏好。每次改色后跑 `python scripts/check_palettes.py`。
3. **一页只允许一个强调色**（`accent`）。`data_*` 只在图表里出现，不许拿去做标题条、图标底色或项目符号。
4. **渐变只允许本文件第 5 节列出的三种**，且必须满足量化条件（ΔL ≤ 0.15、ΔH ≤ 25°）。默认不加渐变；加渐变只用于破除纯色的死板感，不用于"好看"。
5. **禁止项（第 7 节）优先级高于任何"设计感"考虑**。它们每一条都有可核验的理由。

---

## 1. 结论摘要（10 条）

| # | 结论 | 为什么 / 证据 |
|---|---|---|
| 1 | 学术 PPT 的底色应当是**白或近白**（L ≥ 0.90），深色只用于封面、章节页、结论页 | APS 官方口头报告规范：`Maintain high contrast: Use dark text on a white or light background for optimal legibility in illuminated rooms`（[APS Oral presenter logistics](https://www.aps.org/events/logistics/oral-presentations)） |
| 2 | 主文字用**近黑而非纯黑**（#101010–#1B1B1B），次要文字用**中性灰**（#4A4A4A–#5C5C5C） | 纯黑在投影仪上会与白底形成过强反差产生光晕；中性灰可以做出"主次"，而纯黑+纯黑做不出层次。实测本规范 8 套 muted 对底 ≥ 6.38:1，远高于 4.5:1 底线 |
| 3 | 强调色**只能有一个**，且必须**低饱和深色调**（chroma ≤ 0.45） | 大面积/多处强调会让"主次不分"；APS：`Select distinct, dark colors ... Use bold, high-contrast colors`，并明确 `Avoid yellow, light green, pastel, or light gray text on light backgrounds` |
| 4 | 实验点与理论线**用同一套色盲友好骨架**：深蓝=理论，暗赭/暗朱红=实验 | Okabe & Ito 的 Color Universal Design 调色板（[jfly.uni-koeln.de/color](https://jfly.uni-koeln.de/color/)），Nature 官方也直接推荐同一张表（[Nature figure guide](https://research-figure-guide.nature.com/figures/building-and-exporting-figure-panels/)） |
| 5 | **禁止红绿并置**区分数据集 | Nature：`Avoiding red/green combinations and rainbow scales helps readers with colour blindness to distinguish datasets`（同上）；Matplotlib 官方文档：`The most common form of color vision deficiency involves differentiating between red and green. Thus, avoiding colormaps with both red and green will avoid many problems in general.`（[Matplotlib](https://matplotlib.org/stable/users/explain/colors/colormaps.html)） |
| 6 | 连续色阶（热图/能谱）**必须感知均匀**，禁止 jet/rainbow/hsv | Crameri 等 2020, *The misuse of colour in science communication*, Nat. Commun. 11:5444：彩虹色阶会"视觉扭曲数据"，且同一数据变化在不同位置被赋予不同权重（[Nature Comms](https://www.nature.com/articles/s41467-020-19160-7)） |
| 7 | 渐变要"略"，判据可量化：**起止相对亮度差 ΔL ≤ 0.15**，且两端都有色相时 **ΔH ≤ 25°** | 本规范推导（见第 5 节）。反面案例：AI 常见的 `#7C3AED → #3B82F6`，ΔL 只有 0.101（明度上"温和"），但 ΔH = 44.9°，饱和度 0.69/0.73——**它的问题在色相跳变与高饱和，不在明度** |
| 8 | 底色/封面**禁止高饱和色块**（chroma > 0.45） | 清华 VI 把"底色明度"作为强制判据：*当标准色明度小于等于 50% 时，请使用标准色标志；当标准色明度大于 50% 时，请使用标志的反白稿形式*（[清华 VI·色彩规范](https://vi.tsinghua.edu.cn/gk/xxbz/scgf.htm)）——连校方 VI 都按底色明度切换前景，说明大面积底色不是自由发挥项 |
| 9 | 正文**不使用彩色文字** | Nature：`Avoid coloured text ... where colour is not necessary for clarity or scientific meaning, we will recolour text to black or white`（[Nature figure guide](https://research-figure-guide.nature.com/figures/building-and-exporting-figure-panels/)） |
| 10 | 不用图标代替文字标签 | Nature：`Avoid decorative icons which can be misinterpreted`，`Text should be used instead of decorative icons wherever possible`（同上）——这条同时否掉了 AI 味很重的"每页一排图标 + 短词"版式 |

---

## 2. 证据基础（按可信度分层）

证据分三层采信。**第三层只用来解释现象，不作为规则的唯一依据。**

### 第一层：出版方 / 学会 / 标准组织的强制或推荐规范

| 来源 | 关键结论 | URL |
|---|---|---|
| Nature research figure guide — *Building and exporting figure panels* | 遵循 WCAG 2.1 AA；`High contrast text (>4.5 contrast ratio)`；避免彩色文字；避免装饰性图标；推荐色盲友好 8 色表（黑 `#000000`、橙 `#e69f00`、天蓝 `#56b4e9`、蓝绿 `#009e73`、黄 `#f0e442`、蓝 `#0072b2`、朱红 `#d55e00`、红紫 `#cc79a7`）；印刷图字体 5–7pt，推荐 Arial/Helvetica；Extended Data 图片存 **RGB 而非 CMYK** | [link](https://research-figure-guide.nature.com/figures/building-and-exporting-figure-panels/) |
| APS — *Oral presenter logistics*（口头报告规范） | 16:9；深字浅底；正文 ≥ **24 pt**、坐标轴标签 ≥ **18 pt**；无衬线字体（Arial / Calibri / Helvetica）；**图线与数据标记 ≥ 2 pt 粗**；避免浅黄/浅绿/粉彩/浅灰文字压浅底；不要只靠红绿区分数据集 | [link](https://www.aps.org/events/logistics/oral-presentations) |
| APS — *Physical Review B: Publishing Guidelines* | 无障碍要求遵循 WCAG（页面链接指向 WCAG 2.2）：`Clear and easy-to-read figures in accessible color palettes`、`Use of words or symbols (instead of color) to provide meaning` | [link](https://journals.aps.org/prb/authors) |
| APS — *Style Basics* | 图表内容在缩放到期刊页面尺寸后仍须可读 | [link](https://journals.aps.org/authors/style-basics) |
| W3C — WCAG 2.1 | 对比度公式 `(L1 + 0.05) / (L2 + 0.05)`；相对亮度 sRGB 定义（2021 年 5 月起红通道阈值为 **0.04045**） | [TR/WCAG21](https://www.w3.org/TR/WCAG21/) · [relative-luminance](https://www.w3.org/TR/WCAG21/relative-luminance.html) |
| Okabe & Ito — *Color Universal Design* | 色盲友好调色板的**原始出处**（Masataka Okabe, Jikei Medical School；Kei Ito, University of Tokyo；两位本人均为红色盲） | [link](https://jfly.uni-koeln.de/color/) |
| Okabe–Ito 十六进制值（第三方整理） | `#000000 #E69F00 #56B4E9 #009E73 #F0E442 #0072B2 #D55E00 #CC79A7` | [NYU Siegal Lab](https://siegal.bio.nyu.edu/color-palette/) |

### 第二层：科学可视化方法论

| 来源 | 关键结论 | URL |
|---|---|---|
| ColorBrewer（Cynthia Brewer）— *Color scheme types* | 三类色阶的定义与适用：**Sequential** 表示有序数据（明度主导）；**Diverging** 用于有临界值（均值/中位数/零点）的数据，中间浅、两端深；**Qualitative** 不表示大小关系，仅用色相区分名义类别 | [link](https://colorbrewer2.org/learnmore/schemes_full.html) |
| Matplotlib — *Choosing Colormaps in Matplotlib* | 感知均匀色阶是多数场景的最佳选择；**人脑把明度变化读作数据变化**，优于色相变化；Diverging 色阶两端最小 L\* 应大致相等，`BrBG`/`RdBu` 是好的选择；`jet`/`hsv`/`turbo` 的 L\* 上下起伏，**黑白打印后无法解读** | [link](https://matplotlib.org/stable/users/explain/colors/colormaps.html) |
| Crameri, Shephard & Heron 2020 — *The misuse of colour in science communication*, Nature Communications 11:5444 | 彩虹色阶非感知均匀 → 作者/读者在不知情的情况下被色阶"代替解读"；色条必须感知均匀 | [link](https://www.nature.com/articles/s41467-020-19160-7) |
| Crameri — *endrainbow* | rainbow（jet）的具体缺陷清单：色觉缺陷者不可读、黑白打印不可读、感知高度不均匀、感知上无序、掩盖低幅特征、产生虚假边界 | [link](https://www.fabiocrameri.ch/endrainbow/) |

### 第三层：机构视觉识别（VI）与行业观察

| 来源 | 关键结论 | URL |
|---|---|---|
| 清华大学视觉形象识别系统 · 色彩规范 | 校色为**紫、白**两色；规定**玫红色作为渐变辅助色**，"针对不同的应用场景进行搭配，呈现光感效果"；明度 ≤50% 用标准色标志、>50% 用反白稿 | [link](https://vi.tsinghua.edu.cn/gk/xxbz/scgf.htm) |
| 北京科技大学 VI · 学校标准色 | 目录明确分列：学校标准色 / 辅助色系列 / **明度应用规范** / **渐变色彩搭配** / 其他色彩格式；提供 `.ai` 附件下载（具体色值在图片中，**未能核实到数值**） | [link](https://vi.ustb.edu.cn/jcxt/xxbzs/index.htm) |
| 中国科学技术大学 VIS | 以"校徽、校名、标准色"为核心；社区 LaTeX 素材包给出 `\definecolor{ustcblue}{cmyk}{1,0.8,0,0}`（≈ 高饱和蓝），并声明版权归学校所有 | [中科大宣传部](http://xcb.ustc.edu.cn/info/1043/20859.htm) · [ustctug/ustclogo](https://github.com/ustctug/ustclogo) |
| 中国科学院上海应用物理研究所 VI 规范手册（PDF） | 含"标准色"章节，规定标准色用于不同纸材印刷时的一致性（**仅取到检索摘要，未逐页核实**） | [PDF](http://www.sinap.cas.cn/gkjj/xxbs/200909/W020090916547512988495.pdf) |
| 微软 Office 文档主题默认色（Office 官方文档仓库） | `accent1 #5B9BD5`、`accent2 #ED7D31`、`accent3 #A5A5A5`、`accent4 #FFC000`、`accent5 #4472C4`、`accent6 #70AD47` | [OfficeDev/office-js-docs-pr](https://github.com/OfficeDev/office-js-docs-pr/blob/main/docs/powerpoint/use-document-themes-in-your-powerpoint-add-ins.md) |
| AI 紫蓝渐变现象（**行业博客，非权威，仅作现象佐证**） | "violet-to-blue gradient / 饱和 indigo 主色 / 玻璃拟态光斑"已被普遍识别为 AI 生成设计的标志性特征 | [uxskill](https://uxskill.laithjunaidy.com/blog/why-ai-uses-purple-gradients.html) · [honello](https://honello.com/blog/why-ai-websites-have-purple-gradients) · [monstric](https://monstric.com/blog/what-is-ai-slop-in-web-design) |

---

## 3. 八个语义角色

| 角色 | 用途 | 硬性要求 | 禁止用法 |
|---|---|---|---|
| `paper` | 内容页底色 | L ≥ 0.85（近白） | 不做大面积彩色；不做渐变以外的大色块 |
| `ink` | 标题 + 正文 | 对 `paper` **≥ 4.5:1**（本规范实测 ≥ 16.4:1） | 不用纯黑 `#000000`（投影光晕），不用彩色 |
| `muted` | 副标题、图注、页脚、来源行、坐标轴标签 | 对 `paper` **≥ 4.5:1** | 不要用它写正文主体——次要 ≠ 可以读不清 |
| `accent` | 唯一的强调色：章节序号、关键数值、标题旁细色条 | 对 `paper` **≥ 4.5:1**；大面积使用时 chroma ≤ 0.45 | 一页出现两次以上；拿去做背景块 |
| `data_theory` | 理论曲线、解析解、拟合模型的**主线** | 对 `paper` ≥ 3:1 | 不用红色系（红色留给实验/误差） |
| `data_exp` | 实验数据点、测量值 | 对 `paper` ≥ 3:1，且与 `data_theory` 的**色相差 ≥ 90°** | 不与 `data_theory` 同色系（靠明暗区分不够） |
| `data_error` | 误差带填充与描边、误差棒 | 对 `paper` ≥ 3:1（作为**描边**必须达标；作为**填充**按 18–24% 不透明度铺） | 不用高饱和色；不要和网格线同亮度 |
| `warn` | 风险提示、误差来源、注意事项、反面示例标注 | 对 `paper` ≥ 4.5:1（会当文字用） | 不要做成"警告红 #FF0000"，用暗赭红 |

> 细看 `data_error` 那条：WCAG 1.4.11 对"理解内容所必需的图形对象"要求 3:1。一条 18% 透明度的浅色带本身达不到 3:1，所以**达标的责任落在它 0.75pt 的同色描边上**——这是本规范的工程折中，写出来是为了让执行者知道该在哪一层保证可读性，而不是假装色带本身合格。

---

## 4. 八套调色板

> 所有 hex 与对比度均由 [check_palettes.py](../scripts/check_palettes.py) 用 WCAG 公式复算并通过（`python check_palettes.py` → `通过 8 / 失败 0`）。
> **明版 `roles`** 用于内容页；**暗版 `dark_variant`** 用于封面页 / 章节页 / 结论页。

### 4.1 `acad-cud-base` — CUD 基线 · 通用学术底

**适用**：通用学术报告、文献汇报、跨学科场合。以 Okabe–Ito 骨架为底，实验/理论一眼可分。
**不适用**：需要强烈机构色彩认同的场合（换 4.6）。

| 角色 | 明版 | 暗版 |
|---|---|---|
| paper | `#FAFAF7` | `#15181D` |
| ink | `#1B1B1B` | `#E9EBEE` |
| muted | `#575757` | `#A9B1BA` |
| accent | `#00629B` | `#56B4E9` |
| data_theory | `#00629B` | `#6FC0E8` |
| data_exp | `#C24E00` | `#F08A4B` |
| data_error | `#6E7B85` | `#7C8A94` |
| warn | `#9A5200` | `#E0A33C` |

实测：正文 **16.47:1** / 次要 **6.91:1** / 强调 **6.24:1** / 数据元素最低 **4.15:1**；暗版 14.90 / 8.21 / 7.71 / 5.02。

### 4.2 `acad-cryo` — 低温冷青 · 凝聚态

**适用**：低温物理、凝聚态、输运测量、超导。冷青作主色，实验点用暗赭——**刻意避开了红绿并置**。

| 角色 | 明版 | 暗版 |
|---|---|---|
| paper | `#F7FAFA` | `#0F171A` |
| ink | `#0F1D22` | `#E6EDEF` |
| muted | `#4C5F66` | `#9FB2B8` |
| accent | `#0E6B72` | `#4FB3B8` |
| data_theory | `#0E6B72` | `#57BCC1` |
| data_exp | `#A1521B` | `#E8965A` |
| data_error | `#6C8087` | `#7C8F95` |
| warn | `#8E3B2E` | `#E08A72` |

实测：正文 **16.41:1** / 次要 **6.38:1** / 强调 **5.95:1** / 数据最低 **3.94:1**；暗版 15.31 / 8.24 / 7.32 / 5.37。

### 4.3 `acad-optics` — 光学暖纸 · 琥珀强调

**适用**：光学、激光、干涉与衍射、光谱学。暖白纸感底 + 深琥珀强调，理论曲线走深靛蓝。

| 角色 | 明版 | 暗版 |
|---|---|---|
| paper | `#FDFBF6` | `#14120E` |
| ink | `#1A1611` | `#ECE7DE` |
| muted | `#5C5346` | `#B0A695` |
| accent | `#8A5200` | `#D9A24A` |
| data_theory | `#24446E` | `#7FA8D4` |
| data_exp | `#8A5200` | `#D9A24A` |
| data_error | `#7A7264` | `#8C8375` |
| warn | `#96321F` | `#E07A5F` |

实测：正文 **17.40:1** / 次要 **7.30:1** / 强调 **6.18:1** / 数据最低 **4.60:1**；暗版 15.19 / 7.78 / 8.21 / 5.00。
注意：这是唯一一套"暖底 + 冷数据线"的搭配，**暖底只用于内容页**，封面必须走暗版，否则整本会发黄。

### 4.4 `acad-theory` — 石墨推演 · 理论解析

**适用**：理论推导、公式为主体、数值方法。几乎无彩色，只有一处靛蓝强调，把注意力留给公式。

| 角色 | 明版 | 暗版 |
|---|---|---|
| paper | `#FBFBFC` | `#121419` |
| ink | `#17191D` | `#E8EAEE` |
| muted | `#54595F` | `#A6ACB5` |
| accent | `#33456B` | `#8EA6CC` |
| data_theory | `#33456B` | `#8EA6CC` |
| data_exp | `#7A5A3A` | `#C79A6A` |
| data_error | `#6F757E` | `#7B818A` |
| warn | `#9B3A28` | `#DB8370` |

实测：正文 **17.02:1** / 次要 **6.83:1** / 强调 **9.21:1** / 数据最低 **4.49:1**；暗版 15.30 / 8.06 / 7.44 / 4.69。

### 4.5 `acad-materials` — 材料灰绿 · 晶体结构

**适用**：材料、晶体、结构表征；XRD / SEM / TEM 图像旁注与样品对照。

| 角色 | 明版 | 暗版 |
|---|---|---|
| paper | `#F9FAF7` | `#101613` |
| ink | `#131A15` | `#E7EDE8` |
| muted | `#4E5A50` | `#A3B0A5` |
| accent | `#2C6046` | `#6FBF95` |
| data_theory | `#2C6046` | `#6FBF95` |
| data_exp | `#8E5A1E` | `#D9A15C` |
| data_error | `#6B776C` | `#7C8A7E` |
| warn | `#9A3327` | `#E08A78` |

实测：正文 **16.90:1** / 次要 **6.91:1** / 强调 **6.99:1** / 数据最低 **4.47:1**；暗版 15.42 / 8.12 / 8.34 / 5.05。
`accent` 是低饱和深绿（chroma 0.20），**不是纯绿**——纯绿 `#00FF00` 对白底只有 1.37:1，见 7.1。

### 4.6 `acad-plasma` — 放电品红 · 等离子体诊断

**适用**：等离子体、气体放电、光谱诊断。靛蓝画理论、低饱和品红标实验。
**注意**：这套**故意把品红压到 chroma 0.30**，正是为了不撞上 AI 味的紫。封面渐变两端 chroma 仅 0.05/0.03，属于"同色系明度变化"。

| 角色 | 明版 | 暗版 |
|---|---|---|
| paper | `#FAF9FA` | `#15121A` |
| ink | `#1A1519` | `#EDE7EC` |
| muted | `#58505A` | `#B2A7B0` |
| accent | `#7A2E55` | `#D278A6` |
| data_theory | `#2C4A78` | `#86A8D9` |
| data_exp | `#7A2E55` | `#D278A6` |
| data_error | `#6E6670` | `#7F7683` |
| warn | `#97401F` | `#E08A5A` |

实测：正文 **17.16:1** / 次要 **7.38:1** / 强调 **8.51:1** / 数据最低 **5.27:1**；暗版 15.21 / 7.98 / 6.16 / 4.25。

### 4.7 `acad-dense` — 多曲线数据密集图

**适用**：一张图里 4 条以上曲线。纯白底 + 深蓝 / 深橙 / 中性灰三段式，**打印成灰度仍可区分**（靠明度分层，不靠色相）。

| 角色 | 明版 | 暗版 |
|---|---|---|
| paper | `#FFFFFF` | `#101318` |
| ink | `#16181B` | `#E9ECF0` |
| muted | `#525860` | `#A7AEB8` |
| accent | `#0B5394` | `#6FA8DC` |
| data_theory | `#0B5394` | `#6FA8DC` |
| data_exp | `#B45309` | `#E0A458` |
| data_error | `#6B7280` | `#7B828C` |
| warn | `#9C2B1B` | `#DB7A6A` |

实测：正文 **17.79:1** / 次要 **7.18:1** / 强调 **7.84:1** / 数据最低 **4.83:1**；暗版 15.71 / 8.32 / 7.36 / 4.80。

### 4.8 `acad-cupt-hall` — CUPT 答辩大屏 · 最高对比

**适用**：CUPT / 学术答辩现场投影与录屏。纯白或近黑底 + 深墨蓝主色，全场对比度最高（正文 **19.03:1**）。
**推荐作为 CUPT 默认**：答辩现场照明不可控、投影仪品牌未知、常有录屏压缩，这套最抗衰减。

| 角色 | 明版 | 暗版 |
|---|---|---|
| paper | `#FFFFFF` | `#0C0F14` |
| ink | `#101010` | `#F2F4F7` |
| muted | `#4A4A4A` | `#B4BBC4` |
| accent | `#123A63` | `#7FB3E0` |
| data_theory | `#123A63` | `#7FB3E0` |
| data_exp | `#A63A12` | `#E89A6A` |
| data_error | `#606A74` | `#7D858F` |
| warn | `#8E2A16` | `#E08A78` |

实测：正文 **19.03:1** / 次要 **8.86:1** / 强调 **11.60:1** / 数据最低 **5.51:1**；暗版 17.42 / 9.91 / 8.62 / 5.14。

---

## 5. 渐变规则：什么叫"温和略渐变"

### 5.1 量化判据（check_palettes.py 强制执行）

| 判据 | 阈值 | 理由 |
|---|---|---|
| 起止**相对亮度差** ΔL | **≤ 0.15** | 超过就是"强渐变"，视觉上会形成一条明暗带，观众会以为那里有东西 |
| 两端**都有色相**（chroma ≥ 0.06）时，**色相差** ΔH | **≤ 25°** | 这是拦住 AI 紫蓝渐变的那一条。`#7C3AED → #3B82F6` 的 ΔH = **44.9°** |
| 大面积渐变（`kind != "detail"`）端色 **chroma** | **≤ 0.45** | 饱和色块用于底/封面会压暗文字并与数据图抢注意力 |
| `stops` | **严格递增**，全部在 [0,1]，首 ≤ 0.15、尾 ≥ 0.85 | 防止 `[0,0]` 这类无效 stop，也防止渐变没铺满元素 |

> chroma 定义为 `(max(R,G,B) − min(R,G,B)) / 255`，**不是 HSV 饱和度**。原因：`#15121A` 这种近黑在 HSV 里报 S = 0.31，看起来"很彩"，实际几乎是灰的；用 chroma 才反映真实观感。

### 5.2 允许的三种渐变（每套调色板都已生成）

| 名称 | 用途 | 方向 | stops | 实际取值（`acad-cud-base`） |
|---|---|---|---|---|
| `page-wash` | 内容页底的极轻洗色。**只做背景**，不可当分割线或色块 | 90°（垂直） | `[0, 0.55, 1]` | `#FAFAF7 → #ECF2F2`（ΔL 0.077） |
| `cover-veil` | 深色封面页的纵向渐隐。**只允许同色系明度变化** | 135° | `[0, 0.55, 1]` | `#1C2933 → #15181D`（ΔL 0.012，ΔH 11.4°） |
| `accent-rule` | 标题左侧细色条 / 章节页横条 | 0°（水平） | `[0, 1]` | `#00629B → #468DB5`（同色相 ΔH 0.4°） |

全部 24 条渐变的 ΔL 落在 **0.009 – 0.132**，全部通过。

### 5.3 关于"角度"

- 只用 **0°（水平）/ 90°（垂直）/ 135°（对角）** 三种。0° 和 90° 有明确的空间含义（横向=进度、纵向=层级）；135° 只用于封面。
- **禁止 45° 斜切色块**。斜切会形成一条强烈的假边界，与"平和"直接冲突。
- 渐变**默认不加**。这套规则给出一个用不坏的下限，不鼓励到处加渐变。

---

## 6. 对比度规则与实测

### 6.1 计算公式（WCAG 2.x，脚本内自实现）

```
对每个通道 c ∈ {R,G,B}（归一化到 0–1）：
    c_lin = c / 12.92                     if c <= 0.04045
    c_lin = ((c + 0.055) / 1.055) ** 2.4  otherwise
相对亮度 L = 0.2126·R_lin + 0.7152·G_lin + 0.0722·B_lin
对比度   = (L_light + 0.05) / (L_dark + 0.05)
```

阈值来源：[WCAG 2.1](https://www.w3.org/TR/WCAG21/)（1.4.3 正文 4.5:1；大字号 3:1；1.4.11 非文本图形 3:1）。0.04045 这个红通道阈值取自 W3C 相对亮度定义页面，2021 年 5 月前为 0.03928（[W3C](https://www.w3.org/TR/WCAG21/relative-luminance.html)）。

**注意**：WCAG 对比度是 sRGB 定义，与"投影仪实际观感"不完全等价（投影会整体抬黑、降对比）。所以本规范把正文阈值**内定卡在 4.5:1 的下限之上很远**（实测最低 16.41:1），留出投影衰减余量。

### 6.2 全量实测表

| id | 正文/底 | 次要/底 | 强调/底 | 数据最低/底 | 暗版正文/底 | 暗版次要/底 | 暗版强调/底 | 暗版数据最低/底 |
|---|---|---|---|---|---|---|---|---|
| `acad-cud-base` | **16.47** | 6.91 | 6.24 | 4.15 | 14.90 | 8.21 | 7.71 | 5.02 |
| `acad-cryo` | **16.41** | 6.38 | 5.95 | 3.94 | 15.31 | 8.24 | 7.32 | 5.37 |
| `acad-optics` | **17.40** | 7.30 | 6.18 | 4.60 | 15.19 | 7.78 | 8.21 | 5.00 |
| `acad-theory` | **17.02** | 6.83 | 9.21 | 4.49 | 15.30 | 8.06 | 7.44 | 4.69 |
| `acad-materials` | **16.90** | 6.91 | 6.99 | 4.47 | 15.42 | 8.12 | 8.34 | 5.05 |
| `acad-plasma` | **17.16** | 7.38 | 8.51 | 5.27 | 15.21 | 7.98 | 6.16 | 4.25 |
| `acad-dense` | **17.79** | 7.18 | 7.84 | 4.83 | 15.71 | 8.32 | 7.36 | 4.80 |
| `acad-cupt-hall` | **19.03** | 8.86 | 11.60 | 5.51 | 17.42 | 9.91 | 8.62 | 5.14 |

门槛：正文 ≥ 4.5 · 标题 ≥ 3 · 次要 ≥ 4.5 · 强调 ≥ 4.5 · 数据图形 ≥ 3 · 暗版同上。
**结果：8/8 通过。** 复现命令：`cd skills/acadeck/scripts && python check_palettes.py`

---

## 7. 禁用清单：哪些颜色不能用，为什么

### 7.1 高饱和纯红 / 纯绿

| 颜色 | 对白底实测对比度 | 判定 |
|---|---|---|
| `#FF0000` 纯红 | **4.00:1** | 连正文 4.5:1 都不到，且是红绿色盲的主战场 |
| `#00FF00` 纯绿 | **1.37:1** | 灾难级。白底上几乎看不见，投影仪上直接消失 |

**为什么不能用**：① 明度不达标（见上表，本规范用 WCAG 公式实算）；② 红绿并置对红绿色觉缺陷不可分辨，Nature 明确要求 `Avoiding red/green combinations`（[link](https://research-figure-guide.nature.com/figures/building-and-exporting-figure-panels/)），Matplotlib 也给出同样建议（[link](https://matplotlib.org/stable/users/explain/colors/colormaps.html)）；③ 纯色在数码投影上会产生色度溢出（chroma clipping），边缘出现锯齿彩边。
**替代**：实验数据用 `#C24E00` / `#A1521B` / `#B45309` 这类**暗朱红/暗赭**（本规范 `data_exp`），提示/风险用 `#9A5200` / `#8E2B16` 这类暗赭红（`warn`）。

### 7.2 Office 默认主题强调色

Office 官方文档给出的默认强调色及其对白底实测对比度：

| 主题色 | hex | 对白底对比度 | 正文 4.5:1 | 图形 3:1 |
|---|---|---|---|---|
| accent1 | `#5B9BD5` | **2.96:1** | ✗ | ✗ |
| accent2 | `#ED7D31` | **2.77:1** | ✗ | ✗ |
| accent3 | `#A5A5A5` | **2.46:1** | ✗ | ✗ |
| accent4 | `#FFC000` | **1.64:1** | ✗ | ✗ |
| accent5 | `#4472C4` | 4.72:1 | ✓ | ✓ |
| accent6 | `#70AD47` | **2.71:1** | ✗ | ✗ |

（hex 来源：[OfficeDev/office-js-docs-pr](https://github.com/OfficeDev/office-js-docs-pr/blob/main/docs/powerpoint/use-document-themes-in-your-powerpoint-add-ins.md)，微软 Office 加载项官方文档仓库）

**为什么不能用**：**6 个默认强调色里有 5 个连 3:1 的图形对比度都达不到**——这是"图表线画出来看不清"的工程问题，与审美无关。此外 `#4472C4` 一族是"没做设计"的最强信号——它把观众的联想从"学术报告"拉到"公司周报"。
**替代**：用本规范调色板的 `accent`。改主题色是被官方支持的常规操作（[微软支持](https://support.microsoft.com/zh-cn/office/foundations-experiences/change-a-theme-and-make-it-the-default-in-word-or-excel)），没有理由沿用默认值。

### 7.3 彩虹色阶（jet / rainbow / hsv / turbo / gist_rainbow / nipy_spectral）

**为什么不能用**（每条都有出处）：
- **感知不均匀**：同一数据变化在色阶不同位置被赋予不同权重 → 数据被"视觉扭曲"。Crameri 等 2020：作者和读者会在不知情的情况下被色阶代替解读（[Nature Comms](https://www.nature.com/articles/s41467-020-19160-7)）。
- **明度非单调**：Matplotlib 官方文档直接点名 `jet`/`hsv`/`turbo` 的 L\* 上下起伏，**黑白打印后无法解读**（[link](https://matplotlib.org/stable/users/explain/colors/colormaps.html)）。
- **色觉缺陷者不可读**，且**产生虚假边界、掩盖低幅特征**（[endrainbow](https://www.fabiocrameri.ch/endrainbow/)）。
- Nature 也把 rainbow scales 与红绿并置并列为要避免的做法（[link](https://research-figure-guide.nature.com/figures/building-and-exporting-figure-panels/)）。

**替代**：有序数据用单色相 sequential 色阶（明度单调）；有临界值（零点/均值）用 diverging，中间浅两端深，且两端最小 L\* 大致相等——Matplotlib 推荐 `BrBG`/`RdBu`（[link](https://matplotlib.org/stable/users/explain/colors/colormaps.html)）；分类数据用 qualitative，且**不超过 5 类**，超出就拆图。
CD 判据来源：[ColorBrewer scheme types](https://colorbrewer2.org/learnmore/schemes_full.html)。

### 7.4 AI 常见的高饱和紫蓝渐变（最要紧的一条）

典型形态：`#7C3AED（violet）→ #3B82F6（blue）`，或 `#8B5CF6 → #6366F1`，常配"玻璃拟态卡片 + 背后一团模糊紫光斑"。

**为什么不能用（可测）**：
- ΔL = **0.101**（明度上属"温和"，所以单看明度拦不住它）
- ΔH = **44.9°**（远超 25° 阈值）
- chroma = **0.69 / 0.73**（远超 0.45 的大面积上限）

它的"AI 味"来自**色相跳变 + 高饱和**，与明暗无关。本规范的 `check_palettes.py` 会因为 ΔH 和 chroma 两条一起把它拒掉。
**现象侧佐证**（行业观察博客，非权威）：[uxskill](https://uxskill.laithjunaidy.com/blog/why-ai-uses-purple-gradients.html)、[honello](https://honello.com/blog/why-ai-websites-have-purple-gradients)、[monstric](https://monstric.com/blog/what-is-ai-slop-in-web-design) 都把它列为 AI 生成设计的识别特征。

**替代**：需要"有一点颜色"就用 5.2 的 `cover-veil`（ΔL ≤ 0.019，ΔH ≤ 11.4°，纯明度变化）；需要机构感就用该机构 VI 的标准色，但**必须按 `accent` 规则压暗到 4.5:1 以上再用于文字/线条**。

### 7.5 大面积高饱和色块（整页铺色）

**为什么不能用**：① 饱和底会压低文字对比度，投影仪上尤其明显；② 大面积彩色与数据图抢注意力，直接造成"主次不分"；③ 连机构 VI 都把底色明度当强制判据——清华 VI：*明度 ≤50% 用标准色标志，>50% 用反白稿*（[清华 VI](https://vi.tsinghua.edu.cn/gk/xxbz/scgf.htm)），APS 也要求 `dark text on a white or light background`（[APS](https://www.aps.org/events/logistics/oral-presentations)）。
**替代**：深色块只用于封面/章节页/结论页，且用 `dark_variant`（chroma ≤ 0.09）；内容页一律 `paper`。

### 7.6 彩色正文文字

Nature：`Avoid coloured text`，并说明"当颜色对清晰度或科学含义并非必要时，我们会把文字改回黑或白"（[link](https://research-figure-guide.nature.com/figures/building-and-exporting-figure-panels/)）。
**替代**：主次靠 `ink` / `muted` 的灰阶 + 字号字重做，不靠颜色。**一条颜色最多留给一个关键数值**。

### 7.7 装饰性图标代替文字

Nature：`Avoid decorative icons which can be misinterpreted`；`Text should be used instead of decorative icons wherever possible`；`remove superfluous icons from figures`（[link](https://research-figure-guide.nature.com/figures/building-and-exporting-figure-panels/)）。
**替代**：把图标位换成 `muted` 色的短文字标签。

### 7.8 图表阴影 / 3D / 渐变填充的数据条

**判定依据**：本条没有直接引文，属**工程判断**——理由是它会叠加与数值无关的明度变化，与 7.3 中"感知非均匀导致数据失真"的机制同类（[Crameri 2020](https://www.nature.com/articles/s41467-020-19160-7)）。
**替代**：柱/条用纯色 `data_*`，用**基线 + 数值标注**传达量级，不用立体感。

---

## 8. 数据图配色规则

### 8.1 元素—颜色—规格对照

| 元素 | 颜色角色 | 线宽 / 尺寸 | 为什么 |
|---|---|---|---|
| 坐标轴框线、刻度 | `muted` 的 45% 混合（`mix(muted, paper, 0.55)`） | **0.75 pt** | 轴线是结构不是数据；比数据线细一档，视线自然过滤掉它 |
| 刻度标签、轴标题 | `ink`（轴标题）/ `muted`（刻度值） | 幻灯片上 **≥ 18 pt** | APS 明文：`at least 18 points for chart axis labels`（[APS](https://www.aps.org/events/logistics/oral-presentations)） |
| 网格线 | `mix(paper, ink, 0.12)`，虚线 | **0.5–0.75 pt**，间隔 4–6 pt | 网格必须在数据之下。用纸张色向墨色混 12%，保证它一定比任何 `data_*` 浅 |
| **理论曲线** | `data_theory` | **1.5–2.0 pt 实线** | APS 要求图线 ≥ 2 pt；多条理论曲线时**不换颜色，换虚线模式**（实线 / 长虚线 / 点划线），明度不变 |
| **拟合线** | `data_theory` 同色 | **1.0–1.25 pt 虚线** | 与理论线的区别靠"虚实"而不是靠颜色——多一种颜色就多一个需要图例解释的东西 |
| **实验数据点** | `data_exp` | marker **5–7 pt**，描边 0.75 pt（描边用 `mix(data_exp, ink, 0.35)`） | APS：`Ensure graph lines and data markers are at least 2 points thick`，marker 5–7 pt 在投影后仍可辨 |
| 误差棒 | `data_error` | **1.0–1.25 pt**，capsize **3–4 pt** | 误差棒是"数据的精度"，不该比数据本身更抢眼 |
| **误差带** | `data_error`，填充 **18–24% 不透明度** + 同色 **0.75 pt 描边**（描边 70% 不透明度） | 见左 | 3:1 的可读性由**描边**承担（见第 3 节说明） |
| 图例 | `ink` 文字，**无边框、无底色** | 字号与刻度标签同级 | 图例框是纯装饰 |
| 关键标注（箭头/圈注） | `accent`（一页一处） | 箭头 1.0 pt | 强调只能有一个，否则等于没强调 |

**线宽上限 3 pt**：超过就变成"营销图"而不是学术图。这套数值里 `≥ 2 pt` 来自 APS 明文规定，其余为按同一"数据元素比结构元素粗一档、强调元素唯一"原则推导出的工程取值。

### 8.2 配色分配规则

1. **一张图里最多 3 个语义色**：`data_theory` + `data_exp` + `data_error`。第 4 条曲线用**换图或换虚线模式**解决，不加颜色。
2. `data_theory` 与 `data_exp` 的色相差必须 **≥ 90°**。本规范 8 套的实测色相差都在 140°–200° 区间（蓝 ↔ 赭/朱红）。
3. **灰度可读性自检**：把整页截图转灰度，如果理论线与实验点区分不出来，就是不合格。这条来自 Matplotlib 对 `jet`/`hsv`/`turbo` 的批评机制——L\* 不单调则灰度下不可解读（[link](https://matplotlib.org/stable/users/explain/colors/colormaps.html)）。
4. **色盲自检**：不能只靠红绿。Okabe–Ito 原始动机就是两位作者本人是红色盲（[link](https://jfly.uni-koeln.de/color/)）；Nature 也要求用 key/keyline 而不是靠图注里的颜色描述（[link](https://research-figure-guide.nature.com/figures/building-and-exporting-figure-panels/)）。
5. **连续色阶**：单色相 sequential（明度单调）或 diverging（有临界值）；3 类以上连续图**禁止定性色阶**（ColorBrewer：qualitative 不表示大小关系，[link](https://colorbrewer2.org/learnmore/schemes_full.html)）。
6. 图片本身（SEM、XRD 图、光斑照片）**不做色调处理**，只加 `muted` 色标注线与标注文字。

---

## 9. 字体与版式的最小联动规则

配色不能单独成立，以下是必须同时满足的：

| 项 | 规定 | 来源 |
|---|---|---|
| 比例 | **16:9** | APS：`Use a 16:9 aspect ratio`（[link](https://www.aps.org/events/logistics/oral-presentations)） |
| 正文字号 | **≥ 24 pt** | 同上 |
| 坐标轴标签 | **≥ 18 pt** | 同上 |
| 无衬线字体 | Arial / Calibri / Helvetica（中文配思源黑体 / 微软雅黑） | APS 同上；Nature 对图内文字同样要求 Arial/Helvetica（[link](https://research-figure-guide.nature.com/figures/building-and-exporting-figure-panels/)） |
| 图线 / marker | **≥ 2 pt** | APS 同上 |
| 文字颜色 | 只允许 `ink` 与 `muted` 两级灰阶 | Nature：避免彩色文字（同上） |
| 每页强调 | **1 处**（`accent`） | 见第 3 节角色定义 |
| 投影设置 | 关闭蓝光滤镜 / f.lux、关闭 HDR、使用系统默认色彩配置、按投影仪原生分辨率镜像 | APS 给了具体设置清单（同上）——**这一条最容易被忽略：蓝光滤镜会让整套配色的色相整体偏移，你的对比度校验就白做了** |

---

## 10. 自检流程（执行 agent 收尾必做）

```bash
cd skills/acadeck/scripts
python check_palettes.py          # 期望输出：通过 8 / 失败 0，退出码 0
```

校验内容（脚本内用 WCAG 公式重新计算，并比对 `palettes.json` 中声明的数值）：

1. 每套的 8 个角色在 `roles` 与 `dark_variant` 中都存在；
2. 所有 hex 合法（`#RRGGBB`，6 位）；
3. 对比度门槛：正文 ≥ 4.5、标题 ≥ 3、次要 ≥ 4.5、强调 ≥ 4.5、数据图形 ≥ 3（暗版同门槛）；
4. `contrast` 字段中声明的数值与脚本重算值一致（容差 0.05）——防止手改 hex 后声明值变成假数据；
5. 渐变 `stops` 严格递增、落在 [0,1]、首 ≤ 0.15、尾 ≥ 0.85；
6. 渐变"温和"判据：ΔL ≤ 0.15、ΔH ≤ 25°（两端均有色相时）、大面积端色 chroma ≤ 0.45。

任一条不满足 → 退出码 1，逐条打印失败原因。

---

## 附：本文件中"未能核实"的事项（不编造）

| 事项 | 状态 |
|---|---|
| 清华 VI 紫色标准色的具体 hex | **未能核实**——规范以图片给出，网页正文无 hex |
| 北科大 VI 标准色 / 辅助色 / 渐变色的具体数值 | **未能核实**——同样在图片中，仅确认存在"渐变色彩搭配"与"明度应用规范"章节 |
| 中科院上海应用物理研究所 VI 手册的标准色数值 | **未能核实**——仅取到检索摘要片段（"3-1 标准色"），未逐页核对 PDF |
| Nature 作者指南 PDF 中 RGB/CMYK 色偏示例的原文措辞 | **未逐字核实**——`https://www.nature.com/documents/Final_guide_to_authors.pdf` 直连抓取返回 0 字符，仅取到检索摘要级表述 |
| 中科大标准色对应的 RGB/hex | **间接推算**——社区素材包给出 `cmyk(1,0.8,0,0)`，按朴素换算约 `#0033FF`；学校官方 hex **未能核实** |

## 文字"饱满度"：字重与近黑

投影上"发虚、像 AI 写的"通常不是配色问题，是**字重和颜色都太轻**。参考件 `pt(1).pptx`
的 run 统计：

| 指标 | 参考件 | 常见退化 |
|---|---|---|
| 粗体 run 占比 | **27%** | 11–15%（全篇 Regular） |
| 正文色 | `#2F2F2F` / `#333333` | `#4A4A4A` / `#666666`（发灰） |
| 标题色 | `#C00000` 或近黑 | 灰、或与正文同色 |

规范：

1. **标题、关键数字、结论句一律加粗**；正文 Regular；全篇粗体占比目标 **20–30%**；
2. 正文颜色 **#1A1A1A ~ #2F2F2F**；`#4A4A4A` 只留给图注（名字带 `-cap`），
   `#666` 及更浅的一律不用；
3. 中文用微软雅黑 / 思源黑体的 **Regular 或 Medium**，禁止 Light/Thin；
4. 正文 ≥18pt；16pt 已是下限，再小就是"注释"而不是内容。

判据（`score_layout` 会报）：`body-grey`（一页多处浅灰）、`title-grey`（标题用灰）、
`low-bold-ratio`（<12% 加粗）。
