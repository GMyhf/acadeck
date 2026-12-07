# 04 · 模板来源核实 与 原生管线兼容性实测

> **一句话结论**：能合法拿到、又能在本机真 PowerPoint 里跑通"按版式新建页 → 占位符填中西文 → Morph → 存回"的模板，**有 6 个（3 个 CC BY 4.0 + 3 个 MIT）**；
> 但其中只有 **4 个** 真的带"可用的标题/正文占位符"，另外 2 个只是"好看的 deck"。
> 微软官方模板库、IEEE、CERN、清华、中科大的模板**一律不可交付**（许可未核实或明确禁止）。
> 更关键的发现：**市面上的 .pptx "模板"绝大多数是"母版空心的 deck"** —— 5/6 个被测模板的**首个母版**上**没有任何装饰形状**，设计全落在单独页面里；照"母版+版式"的思路接管会得到一张白页。

- 实测日期：2026-11-30
- 实测机器：Windows + **Microsoft PowerPoint 2021 ProPlus x64 LTSC 16.0.14326.20454**（真 COM，非 WPS、非 LibreOffice）
- Python 3.13.9 / python-pptx 1.0.2 / pywin32 晚绑定
- 驱动：`skills/acadeck/scripts/ppt_driver.py`（任务 C 新增 7 个方法：5 个必需 + 2 个配套，见 §5）
- 原始日志：`.recon/templates/verify-*.txt`、`verify-driver-api.txt`、`probe-results.json`、`render-*.png`
- 机器可读清单：`skills/acadeck/data/templates.json`

---

## 0. 结论速览

| 结论 | 模板 | 依据 |
|---|---|---|
| ✅ **可交付**（许可允许改作/再分发） | `cuhk-psychology-pptx`（MIT）、`academic-ppt-template`（MIT）、`scholar-ppt-cn`（MIT） | 仓库 LICENSE 原文 |
| ✅ **可交付 + 需署名** | `ppttemplate-minimal-green` / `-biology-defense` / `-earthy-thesis`（CC BY 4.0） | 仓库 LICENSE + 站点 About 页 |
| ⚠️ **只能参考版式** | beamer（CTAN）、metropolis（CC BY-SA 4.0）、pmichaillat/latex-presentation（MIT） | 均为 LaTeX，不是 .pptx |
| ❌ **不可用于交付** | Microsoft Create、IEEE Brand、CERN、清华 VIS、中科大 VIS | 许可未核实 / 明确禁止 / 需认证 |

**可交付模板 = 6 个**（3 CC BY + 3 MIT）。
其中**能真正驱动"版式→占位符"流水线的 = 4 个**（CUHK、minimal-green、biology、earthy）；另外 2 个（academic-ppt-template、scholar-ppt-cn）版式占位符为 0，只能整页复用或当视觉参考。

---

## 1. 证据边界（先说清楚，避免误信）

| 数据类型 | 获取方式 | 可信度 |
|---|---|---|
| 许可证 | 逐文件读仓库 `LICENSE` / `README` 原文；CTAN 包页 Licenses 栏原文；CC 许可正文 | **高**：原文级 |
| 模板文件结构（母版/版式/占位符/字体/页尺寸） | COM 枚举 + python-pptx 独立复核 + unzip 看 OOXML | **高**：实测值 |
| 兼容性（打开/新建页/填字/Morph/保存/回读） | 本机真 PowerPoint 跑批，日志落盘 | **高**：实测值 |
| 渲染效果（字体回退/溢出） | `Slide.Export` 出 PNG 后人工查看 | 中高：单页静态渲染，不代表全部版式 |
| 机构官网条款 | 抓正文；抓取失败的一律标注 | 中：失败即写"未能核实" |
| 微软模板许可 | 只拿到《Use of Microsoft Copyrighted Content》通页条款，**没有模板级 EULA** | **低**：故判"未能核实 → 不可用" |

**未能核实的一律不作补全**；任何"应该是 CC0/应该可以商用"的推断都不写进结论。

---

## 2. 模板来源清单（按可靠性递减）

### 2.1 LaTeX / Beamer 生态（版式可借鉴，**不是 .pptx**）

#### B1. beamer（LaTeX 演示文稿类）

| 项 | 内容 |
|---|---|
| 来源 | CTAN / beamer 维护者（Joseph Wright、samcarter 等） |
| URL | [ctan.org/pkg/beamer](https://ctan.org/pkg/beamer) |
| 许可证 | 包页 Licenses 栏原文：**Free Documentation License、GNU General Public License v2 or newer、The LaTeX Project Public License 1.3c** |
| 允许改作/分发 | **是**。LPPL 允许使用、修改、再分发；修改版须改名并保留版权声明 |
| 格式 | `.tex`（编译产物 PDF） |
| 母版/版式/占位符 | 不存在 pptx 概念；相应物是 `\usetheme` / frame 模板 |
| 能否直接做交付件 | ❌ **只能参考版式**（本管线是 COM + OOXML，吃不了 .tex） |

#### B2. metropolis（Beamer 学术主题）

| 项 | 内容 |
|---|---|
| 来源 | Matthias Vogelgesang（社区） |
| URL | [github.com/matze/mtheme](https://github.com/matze/mtheme) |
| 许可证 | README `## License` 原文：**Creative Commons Attribution-ShareAlike 4.0 International** |
| 允许改作/分发 | **是**，但"改主题再分发须保留版权声明并沿用 CC-BY-SA"；README 明确 *"This does not affect the presentation that you create with the theme."*（**用它做的演示文稿不受该许可约束**） |
| 格式 | `.tex` |
| 母版/版式/占位符 | 无 pptx 概念；等价物是 metropolis 主题的 frame 模板 |
| 能否直接做交付件 | ❌ **只能参考版式**。可借的只有一条设计原则："唯一装饰是一个可选进度条" |

#### B3. pmichaillat/latex-presentation

| 项 | 内容 |
|---|---|
| 来源 | Pascal Michaillat（个人） |
| URL | [github.com/pmichaillat/latex-presentation](https://github.com/pmichaillat/latex-presentation) |
| 许可证 | `LICENSE.md` 原文：**MIT License, Copyright (c) 2022–present Pascal Michaillat** |
| 允许改作/分发 | **是**（MIT 全套权利） |
| 格式 | `.tex` + `presentation.sty` |
| 母版/版式/占位符 | 无 pptx 概念；版式规则写在 `presentation.sty` 里（标题/正文/留白比例） |
| 能否直接做交付件 | ❌ **只能参考版式**；但它是"学术极简"字号/留白比例的最好参照之一 |

> **这一档的意义**：它们证明"学术模板可以既极简又有辨识度"，也提供了可量化的版式规则（16:9、单一强调色、装饰 ≤1 个）。但**没有任何一个能进 COM 管线**——想用其观感，只能把规则翻译成我们自己的 .pptx 主题。

---

### 2.2 高校 / 学会官方 VI 与演示模板

#### B4. CERN 官方演示模板

| 项 | 内容 |
|---|---|
| URL | [design-guidelines.web.cern.ch/presentations](https://design-guidelines.web.cern.ch/presentations/) |
| 许可证 / 结论 | **不可复制**。下载区 `authentication required`（需 CERN 认证）；页脚 `Copyright © 2026 CERN`；复用须向 CERN Copyright 申请 |
| 格式 | 官方提供 PowerPoint + LibreOffice/OnlyOffice 版本 |
| 母版/版式/占位符 | **未能核实**（文件需认证下载，未取得原件） |
| 能否直接做交付件 | ❌ **不能用**（前序核实，见 [01-color-and-templates.md](../skills/acadeck/references/01-color-and-templates.md) B5） |

#### B5. 清华大学 VIS / 年度演示文稿模板

| 项 | 内容 |
|---|---|
| URL | [vi.tsinghua.edu.cn/mbyzy/qb.htm](https://vi.tsinghua.edu.cn/mbyzy/qb.htm) |
| 许可证 / 结论 | **只能参考，不可复制**。页脚 `© 版权所有 清华大学`；下载实际跳校内信息门户；**对外复用许可未在正文给出，未能核实** |
| 格式 | `.pptx`（按年度、分主题成套发布） |
| 母版/版式/占位符 | **未能核实**（下载跳校内门户，未取得原件） |
| 能否直接做交付件 | ❌ **不能用** |

#### B6. 中科大 VIS / ustclogo 素材包

| 项 | 内容 |
|---|---|
| URL | [github.com/ustctug/ustclogo](https://github.com/ustctug/ustclogo) |
| 许可证 / 结论 | **不可商用、不可改作**。`readme.tex` 声明所有图案/标识/文字组合版权归中国科学技术大学所有 |
| 格式 | `.tex` / `.png` 素材包（logo、标准色） |
| 母版/版式/占位符 | 无（不是演示模板，只是 VI 素材） |
| 能否直接做交付件 | ❌ **不能用** |

#### B7. IEEE Brand Experience 演示模板

| 项 | 内容 |
|---|---|
| URL | [brand-experience.ieee.org/templates/ieee-powerpoint-templates](https://brand-experience.ieee.org/templates/ieee-powerpoint-templates) |
| 许可证 / 结论 | **未能核实**。本次抓取该域直接 `ERR_CONNECTION_CLOSED`；搜索结果摘要只说有 Global View / Event Series 等 PPTX 套件（12.4 MB / 57.2 MB），**摘要不是许可证据** |
| 格式 | `.pptx` |
| 母版/版式/占位符 | **未能核实**（摘要只提到 full set of slides / title / divider / text，未取得原件枚举） |
| 能否直接做交付件 | ❌ **不能用**（未核实 = 不可用；且 IEEE 名称/标识受商标保护） |

---

### 2.3 GitHub 上明确标注 MIT / CC 的学术演示模板（**本任务的主力**）

#### G1. CUHK Psychology Presentation Template（`cuhk-psychology-pptx`）

| 项 | 内容 |
|---|---|
| 来源 | 个人仓库 `quentinlampsy`；README 明示 **unofficial**，非 CUHK 官方 |
| URL | [github.com/quentinlampsy/CUHKPPTTemplate](https://github.com/quentinlampsy/CUHKPPTTemplate) |
| 许可证 | `LISENCE`（原文拼写）文件：**MIT License, Copyright (c) 2024 HaoyuLu / (c) 2025 Lam Tak Kwan** |
| ⚠️ 冲突点 | README `## Important Notes` 同时写 **"Intended for academic and personal use only"**，与 MIT 的"可商用"冲突。**按最保守解释**：只用于学术/个人交付，不把模板当商品再分发 |
| 格式 | `.pptx`（仓库另有 `.ppt` 与 Beamer `.tex`） |
| 母版 / 版式 | 1 母版（**2 个装饰形状**：紫色色带 + CUHK 校徽水印）；5 个版式 |
| 占位符 | "Title and Content" 版式 5 个（TITLE/BODY/FOOTER/DATE/SLIDE_NUMBER），命名 `Holder 2/3/…`（LibreOffice 导出风格，**不规范**） |
| 页尺寸 | **5.04 × 3.78 in（363 × 272.5 pt）**——连 4:3 都不是标准尺寸，更不是 16:9 |
| 能否直接做交付件 | ✅ **能**，但必须：① 去掉校徽（机构标识）；② 归一化页尺寸；③ 只用于学术/个人场景 |

#### G2. Academic PPT Template（`academic-ppt-template`）

| 项 | 内容 |
|---|---|
| 来源 | `yctrrr`（个人仓库，MIT） |
| URL | [github.com/yctrrr/academic-ppt-template](https://github.com/yctrrr/academic-ppt-template) |
| 许可证 | **MIT License, Copyright (c) 2026 Academic PPT Template Contributors** |
| 格式 | `.pptx`（6 页参考 deck，PptxGenJS 生成） |
| 母版 / 版式 | 1 母版、**0 装饰形状**；**1 个版式，名叫 `DEFAULT`，0 占位符** |
| 占位符 | 无。所有文字都是普通形状里的文本 |
| 页尺寸 | 13.333 × 7.5 in（16:9）✅ |
| 能否直接做交付件 | ✅ **能**（许可干净、无 logo），但**版式层不可用**：`AddSlide` 得到白页，只能复制现有页手工改 |

#### G3. scholar-ppt-cn reference template（`scholar-ppt-cn`）

| 项 | 内容 |
|---|---|
| 来源 | `Readon`（个人仓库，MIT） |
| URL | [github.com/Readon/scholar-ppt-cn](https://github.com/Readon/scholar-ppt-cn) |
| 许可证 | **MIT License, Copyright (c) 2026 deathcats4** |
| 格式 | `.pptx`（5 页中文参考模板） |
| 母版 / 版式 | **2 个母版**、7 个版式；母版 1 无装饰、母版 2 有 1 个装饰形状 |
| 占位符 | 坑：名为 **"标题和内容"的横向版式 0 占位符**；唯一带占位符的横向版式是 **"竖排标题与文本"（竖排 VERTICAL_TITLE/VERTICAL_BODY，不能排正文）** |
| 页尺寸 | 13.333 × 7.5 in ✅ |
| 能否直接做交付件 | ✅ **能**（MIT），但只能"整页复用 / 视觉参考"，**不能按版式出页** |

#### G4–G6. PPTTemplate（`ppttemplate-minimal-green` / `-biology-defense` / `-earthy-thesis`）

| 项 | 内容 |
|---|---|
| 来源 | PPTTemplate 站点；索引仓库 [ai-ppt-template/free-ppt-template](https://github.com/ai-ppt-template/free-ppt-template)（595 条模板，`.pptx` 直链托管在 `cdn.ppttemplate.ai`） |
| 站点说明 | [About 页](https://ppttemplate.ai/about) 原文：*"Our designs are produced by an in-house design pipeline that combines curated visual systems with AI-assisted composition"*；*"Editable PowerPoint files are hosted by PPTTemplate and free to download"* |
| 许可证 | 仓库 `LICENSE` 原文：**Creative Commons Attribution 4.0 International (CC BY 4.0)**，覆盖 *"Every presentation template listed in this catalog (the .pptx files and the slide preview images)"*；署名写法：**"Templates by ppttemplate.ai (CC BY 4.0)"**；*"Attribution is not required inside decks you present privately or internally."* |
| 允许改作/分发 | **是**（含商用），**必须署名 + 给许可链接 + 标注是否修改** |
| 格式 | `.pptx` |
| 母版 / 版式 | 1 母版、**0 装饰形状**；11 个标准英文版式 |
| 占位符 | "Title and Content" 版式 5 个（TITLE/OBJECT/DATE/FOOTER/SLIDE_NUMBER），命名规范（`Title 1` / `Content Placeholder 2`） |
| 页尺寸 | 13.333 × 7.5 in ✅ |
| 能否直接做交付件 | ✅ **能**，且是本批**许可最干净**的一档；代价是必须署名，且视觉上"设计在页内不在母版" |

> 说明：这三套来自同一生成器、母版结构完全一致（实测 11 个版式、5 个占位符、0 装饰）。选它们做实测，是因为**只有它们的许可证允许我们把文件留在仓库里并继续改作**。

---

### 2.4 微软官方模板库（create.microsoft.com）

| 项 | 内容 |
|---|---|
| URL | [create.microsoft.com/en-us/templates](https://create.microsoft.com/en-us/templates)（现重定向到 `m365.cloud.microsoft/create`，旧的 `templates.office.com` 已并入 Copilot Create） |
| 可引用的官方条款 | Microsoft《[Use of Microsoft Copyrighted Content](https://www.microsoft.com/en-us/legal/intellectualproperty/copyright/permissions)》原文：<br>① *"You may only copy, modify, distribute, display, license, or sell the content if you are granted explicit permission within the End-User License Agreement (EULA) or license terms that accompany the content…"*<br>② *"Spreadsheets, databases, and PowerPoint decks — You may sell a spreadsheet, database, or PowerPoint deck you made using Microsoft software. …must be created using legitimate, licensed Microsoft software."* |
| 模板级 EULA | **未能核实**。模板页没有单独的许可文本；站点已改成 AI 生成入口，看不到"模板文件可再分发"的授权 |
| 结论 | **可以用它做交付件（deck 是你做的），但不能把模板文件本身当资产再分发**。由于"模板级条款"未核实，按任务硬要求判 **不可用于交付** |
| 能否直接做交付件 | ❌ **不能**（许可未核实） |

---

### 2.5 明确排除：来源不明的"免费模板站"

| 站点 | 处理 |
|---|---|
| Slidesgo / SlidesCarnival / 各类"免费模板"聚合站 | **直接排除**，不进入候选。理由：其条款通常要求保留署名、禁止再分发模板本体、常常夹带水印/图标授权问题；本次未能取得可引用的条款原文（Slidesgo `/terms-of-use` 返回 404），**无法证明允许我们的用法**，按任务要求排除 |
| B 站/网盘流传的"高校模板合集" | **排除**：来源与授权均无法核实 |

---

## 3. 兼容性实测矩阵

### 3.1 总表（6 个真实文件）

图例：`M` = SlideMaster，`L` = CustomLayout，`T` = theme part；"落地"指 `AddSlide` 后幻灯片上**实际出现**的占位符数。

| 模板 | 页尺寸 | 母版(装饰形状) | 版式数 | 选定版式占位符 | AddSlide 落地 | 填中西文 | `a:ea` | Morph | 保存后 M/L/T | python-pptx |
|---|---|---|---|---|---|---|---|---|---|---|
| cuhk-psychology-template | **363×272.5 pt** (5.04×3.78 in) | 1 (2) | 5 | 5 | 2 (TITLE+BODY) | ✅ | ✅ 微软雅黑 | ✅ 3954 | 1/5/1 | ✅ |
| minimal-green-research-defense | 960×540 | 1 (0) | 11 | 5 | 2 (TITLE+OBJECT) | ✅ | ✅ | ✅ | 1/11/1 | ✅ |
| biology-research-defense-lab | 960×540 | 1 (0) | 11 | 5 | 2 (TITLE+OBJECT) | ✅ | ✅ | ✅ | 1/11/1 | ✅ |
| earthy-thesis-presentation | 960×540 | 1 (0) | 11 | 5 | 2 (TITLE+OBJECT) | ✅ | ✅ | ✅ | 1/11/1 | ✅ |
| scholar-ppt-cn-reference | 960×540 | **2** (0/1) | 7 | 0（横向版式） | **0 → 降级手摆** | ✅（手摆路径） | ✅ | ✅ | 2/7/3 | ✅ |
| academic-ppt-template | 960×540 | 1 (0) | 1 | 0 | **0 → 降级手摆** | ✅（手摆路径） | ✅ | ✅ | 1/1/2 | ✅ |

**打开/修复**：6/6 `Presentations.Open` 均无 `ComError`，无"需要修复"提示。
反证方式：打开 → `SaveAs` 新文件 → 比对 zip part 集合。结果只有**新增**的 `ppt/slides/slideN.xml` + rels；唯一"减少"的是 PowerPoint 自己在保存时丢弃的 `ppt/printerSettings/printerSettings1.bin`（3 个模板）。**没有出现 part 被重写/丢弃的修复痕迹**。

### 3.2 逐模板细节

#### (1) CUHK（MIT，5.04×3.78 in）
- `open()` OK；`designs=1`，`page=363.00×272.50pt`。
- 版式：`Title Slide / Title and Content / Two Content / Title Only / Blank`。
- 选定 `Title and Content`：版式上 5 个占位符，`AddSlide` 只落地 **2 个**：`TITLE#0 ("Title 1")`、`BODY#1 ("Text Placeholder 2")`。
- **继承实测**：只写文字、不设格式时，读回 `TextRange.Font.Size` = **12.0 pt（标题）/ 18.0 pt（正文）**（来自版式），而保存后的 OOXML 是 `<a:rPr lang="zh-CN" altLang="en-US"/>` ——**没有任何 `sz`/`latin`/`ea`**。→ 继承是"活的"，不是被烤死。
- 显式设字体后：`<a:rPr … sz="2400" b="0">` + `<a:latin typeface="Arial"/>` + `<a:ea typeface="微软雅黑"/>`。
- 渲染：见 `render-cuhk-psychology-template.png` —— 24pt 标题在 5 英寸画布上**严重溢出**（同一字号在 13.333 in 画布上只有 1/2.6 的相对大小）。

#### (2) minimal-green（CC BY 4.0，16:9）
- 11 个标准版式；选定 `Title and Content` → 落地 `TITLE` + **`OBJECT`**（不是 `BODY`）。
- 只写文字 → 无 `sz/latin/ea`；显式设置 → `sz="2400"`、`latin=Arial`、`ea=微软雅黑`。
- Morph：`EntryEffect=3954` 读回一致，XML 落地 `<p159:morph option="byObject"/>`。
- 保存后 `1 master / 11 layouts / 1 theme` 全在；parts 66→69（+2 slide +2 rels −1 个 printerSettings，净 +3）。

#### (3) biology / earthy（CC BY 4.0，16:9）
- 与 minimal-green 同结构（同一生成器），结果一致；各 15 张 jpg 插图；parts 81→84（同样净 +3）。

#### (4) scholar-ppt-cn（MIT，2 母版）
- `designs=2`：`1_Office 主题`（4 版式）、`2_Office 主题`（3 版式）。
- **坑**：`标题和内容` 版式 **0 占位符**；`标题幻灯片` 也 0；唯一带占位符的横向版式 `竖排标题与文本` 是竖排（`VERTICAL_TITLE`/`VERTICAL_BODY`），不适合正文。
- 因此走降级路径：空白页 + `AddTextbox` 手摆，再设中西文字体 → `sz="2000"`、`latin=Arial`、`ea=微软雅黑`。
- 保存后 `2/7/3` 全在。

#### (5) academic-ppt-template（MIT，PptxGenJS）
- 1 个母版、0 装饰；**唯一版式 `DEFAULT`，0 占位符**；含 2 个 theme part 与 1 个 chart part。
- `AddSlide` OK 但得到**完全空白页** → 降级手摆。
- 结论：这类文件是"deck 不是模板"，**只能整页复用**。

### 3.3 报错原文（逐步记录）

| # | 步骤 | 原文 | 性质 |
|---|---|---|---|
| E1 | 读 `Shape.PlaceholderFormat.Idx` | `AttributeError: <unknown>.Idx` | **COM 限制**：占位符 idx 不可读（只有 `.Type` 可读）|
| E2 | 读 `ThemeFontScheme.MajorFont.LatinFont` | `AttributeError: <unknown>.LatinFont` | **COM 限制**：`ThemeFonts` 集合没有 `LatinFont` 属性 |
| E3 | `ThemeFonts.Item()` 不带参数 | `com_error (-2147352562, '无效的参数数目。', None, None)` | `0x8002000E DISP_E_BADPARAMCOUNT`；`Item` 必须给 1/2/3 |
| E4 | 在 0 占位符页上填标题 | `ComError: no TITLE placeholder on this slide (occurrence=0); present: none` | 预期的业务错误（新方法抛 `ComError`）|
| E5 | 在竖排版式上填 `body` | `ComError: no BODY placeholder on this slide (occurrence=0); present: VERTICAL_TITLE, VERTICAL_BODY` | 同上；提示当前页到底有什么 |
| E6 | 用不存在的版式名 | `ComError: layout 'No Such Layout 12345' not found; available: 1:'标题幻灯片', 2:'标题和内容', …` | 同上 |

> 说明：**没有一条失败出现在 `Open` / `AddSlide` / `SaveAs` 上**。真正会挡住流水线的是"版式里没有占位符"，它是**模板属性**，不是 COM 错误；新方法用 `ComError` 把它显式化。

---

## 4. 六个必须记住的兼容性坑

### 坑 1（最致命）：母版空心化 —— "模板"其实是"一份 deck"

6 个被测文件里，**5 个的“首个母版”装饰形状数 = 0**（只有 CUHK 有 2 个：色带 + 校徽；scholar-ppt-cn 的第二个母版也只有 1 个）。设计元素全部躺在单独页面里（图片 + 普通形状）。

后果：`AddSlide(layout)` 得到的是**干净底页**，不是你在预览里看到的"模板样子"。
判定方法：`list_masters()` 里看母版占位符，再 `list_layouts()` 看版式占位符；两者都空 → 这个文件只能"复制页"用。
**做法**：要么接受"底页 + 自己摆"，要么先做一步"把某页的设计元素搬进母版/版式"（本任务未实现，属设计决策）。

### 坑 2：版式名不可信，同名版式可能 0 占位符

`scholar-ppt-cn` 里有**两个** `标题和内容`，横向那个 0 占位符；`academic-ppt-template` 的 `DEFAULT` 也 0。
**绝不能**用"名字像标题页"来选版式，必须先 `list_layouts()` 看 `placeholder_count`。

### 坑 3：`AddSlide` 只实例化"标题/正文"，不实例化日期/页脚/页码

版式上写着 5 个占位符（含 `DATE/FOOTER/SLIDE_NUMBER`），落地只有 2 个。
日期/页脚/页码属于**母版页脚系统**，要靠 `HeaderFooter` 打开，不会作为普通形状出现。
**影响**：不要循环"版式有几个占位符就填几个"，会误判失败。

### 坑 4：占位符继承是活的，但"没写进 XML"≠"没设上"

- 只填文字：COM 读回 `Font.Size` = 版式值（CUHK：12/18pt），XML 里**没有** `sz`。
- 显式设 `Size=24`：XML 出现 `sz="2400"`。
- 陷阱：**等于默认值的属性会被省略**。文本框默认 18pt → 设 18 时 XML 无 `sz`；设 20/30 才出现。所以"grep `sz=` 判断有没有设字号"是错的，要读回或渲染。
- 同理：**中西文字体设成同一个值时，只写 `<a:latin>`，不写 `<a:ea>`**（实测 6/6）。想验证 `a:ea` 是否落地，必须让 cn≠en。

### 坑 5：主题 ea 字体普遍为空；缺字体不会豆腐块，而是"静默回退"

- 6 个模板的 `theme` 里 `major/minor` 的 **ea 槽位全部为空字符串**（`read_theme_fonts` 实测）。中文实际字体靠版式/母版或系统默认（宋体/等线），**不写 `NameFarEast` 就会随机器漂移**。
- 故意写一个没装的字体（`Fira Sans Condensed NotInstalled`）：COM **接受**，XML 里原样记录 `<a:latin typeface="Fira Sans Condensed NotInstalled"/>`，导出 PNG 显示**正常回退渲染、无豆腐块**。
- 后果：文件在别的机器上会"看起来还行但字形全变"。**交付前必须核对字体是否在目标机安装**；acadeck 的 `theme.example.json` 用 `微软雅黑`/`Arial` 就是为此。
- 三个 CC BY 模板与 CUHK **都没有嵌入字体**（`ppt/fonts/` 为空）。

### 坑 6：页尺寸不归一化 = 必然溢出

CUHK 模板是 **5.04×3.78 in**。同一套 `24pt/16pt` 的字号，在 13.333 in 画布上是正常标题，在 5.04 in 画布上直接压满整页（见 `render-cuhk-psychology-template.png`）。
**规则**：接管任何模板前先读 `PageSetup.SlideWidth/Height`；不是 13.333×7.5 就先决定"缩放画布"还是"按比例重算字号"，不要直接套默认字号。

---

## 5. 已知缺口 与 补法（任务 C）

### 5.1 缺口清单

| 缺口 | 实测证据 | 影响 |
|---|---|---|
| 没有"列出母版/版式"的封装 | 只能手写 `pres.Designs(i).SlideMaster.CustomLayouts(j)` 循环 | 接管模板第一步就得重复造轮子 |
| 没有"按版式新建页"的封装 | `add_slide()` 只接受 `PpSlideLayout` 枚举（默认内置版式），**拿不到模板自定义版式** | 模板的自定义版式根本用不上 |
| 没有"按占位符填字"的封装 | `add_textbox()` 只能加新文本框，绕过了模板继承 | 版式白拿 |
| 没有"读主题色" | 只能自己数 `ThemeColorScheme.Colors(k).RGB` 且要处理 BGR | 配色对不齐 |
| `PlaceholderFormat.Idx` 不可读 | `AttributeError: <unknown>.Idx` | 无法按 OOXML idx 定位占位符 |

### 5.2 新增方法（只增不改，`skills/acadeck/scripts/ppt_driver.py`）

| 方法 | 作用 | 关键实现 / 限制 |
|---|---|---|
| `list_masters(pres) -> List[Dict]` | 每个 design/master 的 `index / design_name / master_name / layout_count / placeholders[]` | 占位符只给 `(ord, type, type_name, name)`；不含 idx（COM 无） |
| `list_layouts(pres) -> List[Dict]` | 全局 1-based `index`、`design_index`、`layout_index`、`name`、`placeholder_count`、`has_title`、`has_body`、`placeholders[]` | 这是"选版式"的唯一可信输入 |
| `add_slide_from_layout(pres, layout_name_or_index, index=None)` | `Slides.AddSlide(pos, CustomLayout)` 的封装 | 名称解析顺序：精确 → 忽略大小写 → 唯一子串；歧义/找不到都抛 `ComError` 并列出可用名 |
| `fill_placeholder(slide, idx_or_type, text, *, occurrence=0, cn_font, en_font, cs_font, size, bold, italic, color_rgb)` | 填占位符 + 设中西文字体 | 按 **(type, occurrence)** 定位；`BODY/SUBTITLE/OBJECT` 视为同一"内容族"自动降级；失败抛 `ComError` 并回显"这页到底有什么" |
| `read_theme_colors(pres, design_index=1) -> Dict[str,str]` | 12 个主题色槽 → `#RRGGBB` | OLE 是 **BGR**，已按 `r=v&0xFF, g=(v>>8)&0xFF, b=(v>>16)&0xFF` 解码 |
| `read_theme_fonts(pres, design_index=1) -> Dict[str,str]` | `major/minor × latin/ea/cs` | `ThemeFonts.Item(1..3).Name`；未设置的槽返回空串 |
| `read_placeholder_idx(shape)` | **`NotImplementedError`**（附原因） | COM 不暴露 `p:ph@idx`；要 idx 请从保存后的 OOXML 读 |

新增枚举：`PlaceholderType`（`PpPlaceholderType` 1–18）、常量 `THEME_COLOR_SLOTS`、`CONTENT_FAMILY`、`placeholder_type_name()`；`SaveFormat` 只**追加** `POTX = 26`（实测：26 是 `.potx`，写错会被 `DISP_E_EXCEPTION` 拒绝）。

### 5.3 新方法的实测验收

日志：`.recon/templates/verify-driver-api.txt`（4 个模板逐个跑通 + 负例 + `.potx` 回读）

| 用例 | 结果 |
|---|---|
| CUHK：`list_layouts` 5 条 → `add_slide_from_layout("Title and Content")` → 填 title/body | ✅ 落地 `Title 1` / `Text Placeholder 2`，`a:ea=微软雅黑`，Morph 落地 |
| minimal-green：`fill_placeholder(slide,"body")` 但版式只有 `OBJECT` | ✅ **自动降级到 OBJECT**（`Content Placeholder 2`），并写日志 |
| scholar / academic：0 占位符版式 | ✅ `AddSlide` 成功但 0 占位符；填字抛 `ComError`（明确列出 `present: none`）→ 触发手摆降级 |
| 负例：不存在的版式名 / 缺 `CHART` 占位符 / 无 `SLIDE_NUMBER` | ✅ 全部抛 `ComError`，消息含可用项 |
| `.potx` 往返：`SaveFormat.POTX=26` → `SaveAs` 4 个 .potx → 重新 `open()` | ✅ `14 slides / 5 layouts / 1 master` 可读，主题色/字体可读 |
| 保存后复核 | ✅ 6/6 `verify_pptx` 通过：母版/版式/主题 part 全在、`p159:morph` 在、python-pptx 可读。`a:ea` 在 4 个“版式路径”模板上由占位符写入；2 个 0 占位符模板的 `a:ea` 落在探针的手摆文本框上（API 验收里这两例无可填占位符，`ea=None` 属预期）|

> 4 个 `.potx` 均在 `.recon/templates/out-api-*.potx`。**注意**：仓库里没有拿到"外部真实 .potx 源文件"（许可清晰的 .potx 极难找），`.potx` 支持是用"真实 .pptx → SaveAs 26 → 重新打开"证明的，这一点如实记录。

---

## 6. 如何复现

```bash
# 1) 全量兼容性探针（6 个真实模板 → verify-<name>.txt + render-<name>.png）
python .recon/templates/probe_templates.py

# 2) 新驱动方法验收（4 个模板 + 负例 + .potx 往返）
python .recon/templates/test_new_api.py

# 3) 单文件快跑
python .recon/templates/probe_templates.py --only cuhk
```

产物：`probe-results.json`（机器可读矩阵）、`verify-*.txt`（逐步骤日志）、`render-*.png`（导出页）、`out-api-*.pptx/.potx`。

---

## 7. 未能核实清单（不得当作已确认）

| 项 | 状态 |
|---|---|
| IEEE Brand 模板的授权条款原文 | **未能核实**（页面 `ERR_CONNECTION_CLOSED`；仅搜索摘要） |
| Microsoft Create 模板的**模板级** EULA | **未能核实**（只有集团级版权指南；站点已改 AI 入口） |
| ppttemplate.ai 的"AI 生成、无第三方素材"声明 | **只有站点自述**，未做素材溯源比对（无嵌入字体、无 watermark 是实测事实） |
| `quentinlampsy/CUHKPPTTemplate` 的 MIT 与 README "academic and personal use only" 冲突，法律上以哪个为准 | **未有法律意见**；本文件按最保守解释处理 |
| Slidesgo / SlidesCarnival 的具体条款 | **未取得**（`/terms-of-use` 404），按要求直接排除，不下许可结论 |
| 各模板在"目标交付机"上的字体可用性 | 只核了**本机**；目标机需另测 |

---

## 8. 给下游的硬规则（摘）

1. **先许可，后技术**：`templates.json` 里 `license_allows_redistribute=false` 或 `verdict=unusable` 的，一律不进交付件。
2. **先列版式，再挑版式**：`list_layouts()` → 选 `placeholder_count>0` 且 `has_title and has_body` 的横向版式；名字只作辅助。
3. **占位符优先**：能填占位符就不要加文本框（继承几何/字体/配色）。
4. **中文必须显式 `NameFarEast`**，不要相信主题 ea。
5. **页尺寸先归一**：不是 13.333×7.5 先换算字号/画布。
6. **失败了就降级**：0 占位符 → 空白页 + `add_textbox` 手摆，并按 8pt 网格对齐。
7. **保存后必须复核**：`verify_pptx()` + unzip 看 `a:ea` / `p159:morph` / 母版/版式/主题 part 是否还在。

面向执行 agent 的逐步清单见 [references/16-template-intake.md](../skills/acadeck/references/16-template-intake.md)。

## 8. 非 16:9 模板怎么归一（实测，2026-11-30）

`template_flow.open_skeleton(..., fit=...)` 提供三种映射，实测对比（`cuhk-psychology`，4:3 5.04×3.78in → 16:9 960×540pt）：

| fit | 缩放因子 | 渲染结果 | 代价 |
|---|---|---|---|
| `stretch`（默认） | sx **2.645** / sy **1.982** | 铺满画布 | 校徽被横向拉宽 33%（盾形变扁）；**未越界**——校徽贴边与裁切是模板图片自带的，4:3 原样里同样被裁 |
| `uniform` | sx = sy = **1.982** | 校徽保持盾形、全部落在画布内 | 左右各留白（设计不再铺满） |
| `spread` | 位置 sx **2.645** / 尺寸 **1.982** | 元素向两侧散开填满画布，**形状不变形**；全出血背景横向拉满 | 位置与尺寸用不同因子，需要逐形状判断谁是背景（≥90% 源宽即为背景） |
| `none` | 1.0 | 只改画布不缩放 | 内容挤在左上角，基本不可用 |

**判据**：

| 模板特征 | 选哪个 |
|---|---|
| 有校徽 / 印章 / 圆形 logo | **`spread`**（不变形且不留白；实测 CUHK 渲染合格） |
| 同上但没有全出血背景 | `uniform` |
| 纯文字版式、装饰只有色块与线 | `stretch`（色块拉宽看不出来） |
| 本来就是 16:9 | 无需归一（`verdict=usable`） |

**`uniform` 留白的处理**：若模板背景是纯色，在母版最底层补一个满画布矩形填该色，白边就消失；
这属于一次性手工修整，做完要在 `manifest.json` 记一笔，别每次重来。

**更根本的建议**：优先用**原生 16:9** 的模板。入库的 5 个里有 3 个是 16:9 全可用，
除非特定机构 VI 必须用 4:3，否则不要为了模板去做归一。

**验证要求**：归一后必须**渲染看**，不能只看 XML——这次就是靠渲染才发现**校徽被压扁**的
（`open_skeleton` 的自检只说"装饰包围盒都在画布内"，而变形恰恰不改变包围盒）。

**注意区分两件事**（我第一版文档说错了）：校徽贴边/被裁是**模板自带设计**（4:3 原图里也裁），
不是归一化造成的越界；归一化真正的代价只有**非等比变形**。

## 9. 模板的两种用法（推荐第一种）

| 用法 | 动作 | 什么时候用 |
|---|---|---|
| **实例页替换**（推荐） | `open_template` → `list_example_pages` → `clone_page` → `replace_text({"ph:title": …})` | 模板里有结构相近的页；想保留母版装饰与版式 |
| 骨架重建 | `open_skeleton`（删光示例页）→ 逐页新建 | 模板只剩母版、示例页全是无关内容 |

实测（CUHK 模板）：`list_example_pages` 能读出每页的标题与结构（5 个形状/有图/有表），
`replace_text({"ph:title": …})` 命中 `object 3` 并保留原格式——按字面匹配提示文字则
**0 命中且不报错**，这是最容易踩的坑。
