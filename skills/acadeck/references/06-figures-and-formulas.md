# S5 · 素材准备：装置图与公式

> 目标：装置图**看得懂、有立体感、标注清楚**；公式**渲染正确且可编辑**。
> 本文件的所有技术结论都来自对参考件 `[2]` 的实际解析（见 `docs/reference-deck-analysis.md`）。

---

## 1. 素材的四条技术路线（按"可编辑性"排序）

选定原则：**能原生就原生**。因为交付要求是"在 PowerPoint 里能改"。

| 路线 | 技术 | 可编辑 | 清晰度 | 工作量 | 用在哪 |
|---|---|---|---|---|---|
| **A 原生形状** | `p:sp` + `prstGeom` / 自由曲线 / 连接线 | ★★★★★ 完全可改 | 矢量无限 | 高 | 示意图、框图、坐标轴、光路、标注 |
| **B 原生 3D 模型** | `am3d:model` + `.glb`（glTF2） | ★★★★ 可换角度/材质 | 真 3D | 中 | 装置实体、需要"立体情况"的部件 |
| **C 矢量图** | SVG（`asvg:svgBlip`）/ EMF | ★★ 只能整体缩放 | 矢量 | 低 | 复杂机构外表、仪器截图矢量化 |
| **D 位图** | PNG（≥2× 目标尺寸） | ★ 不可改 | 受分辨率限 | 最低 | 照片、渲染图、显微照 |

**硬规则 · 禁止**：把示意图画成"网页截图"或"HTML 渲染后贴图"。这是 P5（不可编辑）的直接来源。

**参考件的实际用法**（可复刻）：116 PNG + **10 EMF**（矢量装置图）+ **4 SVG** + **2 GLB（真 3D）** + 6 MP4。即：**主体用 A，立体件用 B，复杂外表用 C，照片用 D**。

---

## 2. 装置图：三种立体表现## 1.5 画之前先答三问（机构关系）

答不出就别画，去问内容负责人：**谁夹着谁？谁驱动谁？运动朝哪？**

正确的关系（竖直盘 + 两侧驱动轮夹持 + 法向预压）：

![竖直盘与两侧驱动轮](../assets/figures/apparatus-correct.png)

看起来也像装置图、但**关系是错的**（一个平放的大圆 + 下方单轮托着）：

![错误的机构关系](../assets/figures/apparatus-wrong.png)

两张图的坐标都"合理"，差别只在关系。评审不会说"坐标歪了"，只会说"这不是那台机器"。



装置图要呈现立体情况。三条路，按成本递增：

### 2.1 2.5D 形状拼装（首选，工作量可控）

用原生形状 + 渐变 + 阴影 + 透视，在平面上"做出"立体感。

- 圆柱/管：`prstGeom` 用 `can`（圆柱），加线性渐变（亮边 + 暗边），顶部椭圆单独画。
- 金属件：浅灰渐变 + 细高光条（一条 0.5pt 白线，透明度 40%）。
- 玻璃/透镜：半透明填充（alpha 15%）+ 边缘 1pt 亮线 + 背后内容可见。
- 光路：`straightConnector` + 箭头，或自由曲线的 `prstGeom="curvedConnector3"`；激光用红色 + 发光（`glow`）。
- **关键**：所有部件 `!!scene-` 前缀，跨页不动，便于 Morph 推镜。

**判据**：观众能说出"光从哪进、经过什么、到哪去"，且能指出测量段在哪。

### 2.1b 让示意图不像"漂浮的灰盒子"

只画元件、不画底座与轴线，观众看到的是**一堆散落的矩形**——一眼就是 AI 味。

真实光路图有三样东西是不可省的：

| 元素 | 作用 | 做法 |
|---|---|---|
| **导轨 / 光学平台基线** | 给所有元件一个共同基准，暗示"它们装在同一台设备上" | 一条浅灰细长矩形（h ≈ 6pt，`#EDEDED`），从头贯到尾 |
| **光轴** | 让元件沿一条线排列，而不是各摆各的 | 一条细线（1pt，虚线）；通电后变成实线光路 |
| **元件等距/成组** | 传递"同一系统"的节奏 | 元件中心都落在光轴上；间距成比例 |

**硬规则**：任何装置/光路示意图，先画**基线 + 光轴**，再放元件。少了这两条，元件再精致也像素材堆。

**更硬的规则**：动笔前必须先有**朝向与部件清单**（见 `17-material-and-figures-subagent.md` §2.5）。轮子朝向画反这类错，根因是没有"朝向"这份事实，与画技无关。有 CAD 渲染/实拍时优先直接用它加引线标注，别重画。

**进阶（Morph 可做）**：把"虚线光轴 → 实线光路"做成相邻两页的同一对象（同名 `!!k-axis`），Morph 会平滑地把灰虚线变成红实线——观众看到的是"光通了"，而不是"换了一张图"。

### 2.1c 真实感的四件套，以及一个静默陷阱

平面示意图要"不像 PPT 默认图形"，靠四样东西叠加：

| 手段 | 参数（实测可用） | 作用 |
|---|---|---|
| **外阴影** | `blurRad ≈ 6~7pt`、`dist 3.5pt`、`dir 90°`、透明度 60% | 让元件"浮"在台面上 |
| **双色渐变** | 上亮下暗（如 `#F2F2F2 → #C9C9C9`，90°） | 金属/玻璃的体积感 |
| **镜面高光** | 顶部一条 `#FFFFFF`、透明度 40~55% 的细长条 | 反光，让平面像有厚度的实体 |
| **光晕 glow** | 光路/激光 `rad ≈ 4~10pt`、透明度 35~55% | 读作"在发光"，而不是一根红线 |

**静默陷阱**：PowerPoint COM 的 `Shape.Shadow` 在部分形状上**不报错也不生效**——
实测给 43 个形状设 shadow，产出 XML 里 `<a:outerShdw>` 计数为 **0**，而 `<a:glow>` 正常写入。
更坑的是：glow 会占用 `<a:effectLst>` 容器，若你的后处理判断"已有 effectLst 就跳过"，
阴影会全部被挡掉。

**硬规则**：阴影/发光/柔边走 **COM**（`Shape.Shadow` / `Shape.Glow` / `Shape.SoftEdge`，2026-12-06 实测全部可用）：

```python
shp.Shadow.Visible = -1      # msoTrue
shp.Shadow.Type = 2          # 外阴影
shp.Shadow.OffsetX = 3
shp.Shadow.Blur = 4
shp.Shadow.Transparency = 0.6
shp.Glow.Radius = 6
shp.SoftEdge.Radius = 4
```

`scripts/add_effects.py`（写 XML）**只在离线抢救时用**——COM 做不到的组合效果才回退到它，且必须回开验证。

### 2.2 原生 3D 模型（要"真立体"时用）

PowerPoint 原生支持 glTF `.glb`（2019+ / M365）。参考件用的就是这个：

```
am3d:model → am3d:raster + am3d:objViewport
             am3d:camera (lookAt, pos, up, perspective)
             am3d:ambientLight + am3d:ptLight
             am3d:preTrans / am3d:postTrans (rot, scale, trans)
```

做法：
1. 建模（Blender / FreeCAD / Fusion）→ 导出 `.glb`。
2. 插入：PowerPoint「插入 → 3D 模型」，或 COM `Shapes.Add3DModel(path)`。
3. **调机位**：在 PowerPoint 里摆好视角，这一步**不要用代码猜**（相机参数极难手调）。
4. 保存后 XML 里就带 `am3d:*`，后续可脚本改位置但不能改机位（改了会崩）。

**参考件的 3D 用法是成功的**（已核实）：p15–p18 嵌了 2 个真实 glTF 2.0 模型（各 1252 B，36 顶点，包围盒 300×4×49 的一块薄板），每页配 `am3d:raster` 降级图。框尺寸**按用途设计**：p15 的悬臂梁是 **5.76 × 0.08 in 的细条**（灰条就是那根梁），p16 是 **14.87 × 4.66 in 的大板**，p17/p18 为 2.71×3.91 / 2.40×3.79 in。

**验收陷阱**：PowerPoint 的**无头导出 PNG 不执行 GPU 3D 渲染**——那几页导出后只剩扁片轮廓，看着像"3D 失败"；在 WPS 与 PowerPoint 放映视图里正常。

**硬规则**：3D 的效果验收必须用**真实放映端**（PowerPoint/WPS 放映视图或屏幕截图），**不能用 COM 无头导出、也不能用 PDF 转图**来判断。只拿到导出图的审核者会系统性地误判 3D 页。

**硬规则**：3D 模型**必须**同时存一份静态渲染图（PNG/EMF）放在下一页或备注里。理由：低版本 PowerPoint / WPS / 投影仪可能不支持 3D，放不出来就彻底白屏。**必须有降级图**。

### 2.3 外部渲染成图（最省事，但不可改）

Blender/C4D 渲一张带阴影的等轴测图 → PNG（≥2000px 宽）→ 插入。

只用在这些情况：装置极复杂、时间不够、且**不需要在 PPT 里改**。

---

## 3. 图上标注规范

**硬规则**：标注用**原生文本框 + 形状**，不烧进图片像素。

| 元素 | 规范 |
|---|---|
| 引线 | `straightConnector` 或 `elbowConnector`，1pt，末端箭头 `tailEnd type="triangle"` |
| 引线起止 | 起点贴部件边缘（不压部件），终点距文字 0.15cm |
| 标注字号 | 正文的 **60%~70%**（正文 18pt → 标注 11~12pt），最小 10pt |
| 编号 | 用 `①②③` 还是 `(1)(2)(3)`：**统一一种**，全篇不变 |
| 颜色 | 标注文字用 `muted`（次要色），引线比文字再淡一档 |
| 端点 | 不接部件的一端不画箭头（不要两头箭头） |
| 避免交叉 | ≥2 条引线交叉时，改布局而不是硬连 |

**硬规则 · 禁止**：在图片上直接画字（用画笔/PS 烧进像素）。理由：改不了、缩放糊、和正文对不齐。

图标：从 `assets/icons/` 取，**不用 emoji**。

---

## 4. 公式：唯一正确做法

### 4.1 结论先行

| 方式 | 可编辑 | 渲染正确 | 判定 |
|---|---|---|---|
| markdown / 纯文本塞文本框 | ✅ | ❌ 上下标/分式/积分全废 | **禁止** |
| LaTeX 截图贴图 | ❌ | ✅ | **仅疑难兜底** |
| **OMML 原生公式对象** | ✅ | ✅ | **必须** |

参考件 13 页里共 81 个数学元素，全部是原生 OMML——照此做。

### 4.2 技术路径（已在本机验证可行）

OOXML 里 PPT 的公式结构：

```xml
<a:p>
  <a:pPr algn="l"/>
  <a14:m>
    <m:oMathPara>
      <m:oMathParaPr><m:jc m:val="centerGroup"/></m:oMathParaPr>
      <m:oMath>
        <m:r><a:rPr lang="en-US" b="1" i="1">
          <a:latin typeface="Cambria Math"/> …
        </a:rPr><m:t>x</m:t></m:r>
        …
      </m:oMath>
    </m:oMathPara>
  </a14:m>
</a:p>
```

**生成流水线**：

```
LaTeX  ──latex2mathml──▶  MathML  ──MML2OMML.XSL──▶  OMML  ──包进 a14:m──▶  PPTX
```

- `MML2OMML.XSL` 是 **Office 自带的**：`C:\Program Files\Microsoft Office\root\Office16\MML2OMML.XSL`（本机已确认存在，155KB）。用它做 XSLT 转换，结果与 PowerPoint 自己插入的公式**完全一致**。
- 脚本：`scripts/latex_to_omml.py`（S5 会用到）。

### 4.3 文本框的两条关键设定（否则公式会错位/裁切）

参考件的方框里 `<a:bodyPr wrap="none" ...><a:spAutoFit/></a:bodyPr>`：

- **`wrap="none"`**：禁用自动换行，否则长公式会在页宽处断行，变成两截。
- **`spAutoFit`**：形状随公式自动缩放，避免上下被裁。

**硬规则**：公式所在文本框必须 `wrap="none"` + `spAutoFit`，且**单独成框**（不要和正文混在一个 text frame 里）。

### 4.4 字体

- 公式一律 **Cambria Math**（`panose="02040503050406030204" pitchFamily="18" charset="0"`）。这是 Office 的数学字体，换别的字体会导致符号缺失。
- 公式**不跟随正文中文字体**。中文说明文字放在公式外侧，不进 `m:oMath`。
- 公式内变量用斜体（`i="1"`），单位与函数名用正体。

### 4.5 硬规则：公式形状是 Choice/Fallback 成对的

这条最容易漏，漏了不会报错，只会在**旧版 PowerPoint / PDF 转换 / 某些投影软件**里显示旧公式。

PowerPoint 把每个公式形状写成一对：

```xml
<mc:AlternateContent>
  <mc:Choice Requires="a14">
    <p:sp> … <a14:m><m:oMathPara>…</m:oMathPara></a14:m> … </p:sp>   <!-- 原生公式 -->
  </mc:Choice>
  <mc:Fallback>
    <p:sp> … <a:t>λ = (2dsinθ)/(n)</a:t> … </p:sp>                   <!-- 纯文本近似 -->
  </mc:Fallback>
</mc:AlternateContent>
```

**硬规则**：改公式必须**两个分支一起写**——Choice 写 OMML，Fallback 写该公式的纯文本近似。只写 Choice 等于对老阅读器撒谎。

参考件实测：slide15 有 4 个公式形状（id 13/14/25/16），每个都是 Choice+Fallback 成对，Fallback 里是 `\xa0` 或纯文本。我们注入后 Choice 拿到原生公式、Fallback 拿到 `λ = (2dsinθ)/(n)`。

> 实现：`scripts/inject_omml.py`。注意 `p:sp` 的父节点是 `mc:Choice` 而不是 `AlternateContent`，找兄弟分支要向上爬两层。

### 4.6 分级降级链

1. **首选**：`latex → MathML → MML2OMML.XSL → OMML`（脚本自动）。
2. **次选**：把 MathML 放剪贴板（`MathML` flavor），PowerPoint 粘贴时自动转成公式对象。
3. **再次**：PowerPoint 公式编辑器的线性格式（`Alt+=` 后用 LaTeX 式线性输入，如 `\int_0^1`）。
4. **兜底（仅疑难）**：LaTeX 渲染成高 DPI PNG（600dpi，透明底），并在讲稿备注里写原始 LaTeX 供日后重制。

**硬规则**：走兜底时必须在 `work/formulas.json` 里登记 `{id, latex, reason, screenshot_path}`，方便以后补成原生公式。

---

## 5. 素材产出清单与校验

`work/assets/` 下：

```
assets/
├─ figures/      # 示意图、框图（SVG 优先）
├─ photos/       # 原始照片（未裁切，保留原图）
├─ models/       # .glb 及对应的降级 PNG
├─ renders/      # 外部渲染图
└─ manifest.json # 每个素材：id, path, kind, bbox_hint, credits, license
```

校验（`scripts/check_assets.py`）：

- [ ] 每张图有 `source` 与 `license`（参考件里若用到他人图，必须可追溯）
- [ ] 位图宽度 ≥ 目标显示宽度的 2 倍
- [ ] 每个 `.glb` 都有同名降级 PNG
- [ ] 没有"烧进像素的文字"（人工抽查）
- [ ] 没有 emoji
- [ ] 公式全部登记在 `formulas.json`，且 `native|fallback` 标注正确

---

## 6. 常见错误

| 错误 | 后果 | 正解 |
|---|---|---|
| 用 markdown 写公式进文本框 | 上下标丢失、分式变斜杠 | OMML |
| 公式和正文同一文本框 | 换行位置不可控 | 单独成框 + `wrap="none"` |
| 位图只有 800px 宽就铺满页 | 投影糊 | ≥2× |
| 3D 模型无降级图 | 旧版/投影仪白屏 | 必配 PNG |
| 引线两头箭头 | 看不出指向 | 只一端 |
| 在图片里画字 | 不可改、不对齐 | 原生文本框 |
| 示意图是网页截图 | 不可编辑（P5 复发） | 原生形状重绘 |

### 3.5 示意图里的几何必须与标注数值一致

实例：摆图画了 22°，标签写 θ₀ = 30°。**渲染出来一眼能看出**，但 XML 里查不出来
（图内语义不在文本里），所以自动检查帮不上忙，只能靠一条人工规则：

> 图里出现的角度、长度比、箭头方向，必须与标签上的数字**同源**——同一个变量只算一次，
> 算完把值写进 `plan.json` 的 `figure_facts`，画图时从那里读，不要另抄一份。

有 `figure_facts` 之后，改数就改一处；没有的时候，图和标签各写各的，必然飘。

> **调用要求**：`--latex` 必须同时给 `--slide`（或 `--marker`/`--shape-name`），
> 否则无法定位注入位置，脚本会直接报错返回 2。
>
> **实测风险（2026-12-01）**：`inject_omml.py` 产出的 deck 在某些 PowerPoint 版本上
> `Open` 直接 `DISP_E_EXCEPTION`（4 个文件复现）。所以注入后**必须回开验证一次**：
> 能打开、且 `p:oMathPara` 数量对得上，才算成功；打不开就退回富文本 run（真上下标），
> 一行命令 `ops.text_formula(...)` 就是那条退路；
> 并在交付说明里写明"公式不可编辑/不可搜索"。

## 图的打磨边界

| 图类型 | 处理 |
|---|---|
| 实拍图（装置、现象、屏幕） | **不美化**：不调色、不抠图、不加滤镜。观众要相信这是原始证据 |
| 模拟图（示意图、光路、受力） | **要打磨**：线宽统一、箭头一致、标注对齐、配色取自主题 |
| SVG / GLB / 矢量素材 | **要打磨**：检查线宽与字体是否与全篇一致，导入后重新对齐，不直接缩放 |
| 数据图（曲线、柱状、热图） | 用原生图表重新画，不用截图；坐标轴、单位、刻度必须齐 |

判据：**观众会不会把它当"证据"**。当证据的（实拍）少动；当"解释"的（模拟/示意）多做。

## 数学格式的硬规则（写错就是错，不是风格）

幻灯片上**不允许**出现这些字符来代替排版：

| 禁止 | 观众看到 | 正确做法 |
|---|---|---|
| `_` | `k_s`、`v_p` | 真下标：`ops.text_formula([("k",""),("s","sub")])` 或 OMML |
| `^` | `x^2` | 真上标：`ops.text_formula([("x",""),("2","sup")])` |
| `√`（字符） | `2√(k/m)` 没有横线 | OMML 根式；退而用画出来的根号（横线 + 斜钩） |
| `$...$` / `rac` / `\sqrt` | 原样命令 | 转 OMML 或富文本 |

`score_layout` 会逐页报 `literal-underscore` / `literal-caret` / `char-radical` /
`latex-residue`，每条都算 warn。

**分母与多行**：行内用 `a/b` 可以；**分式一多行、或分子分母本身带运算**，就必须上下排
（OMML 的 `m:f`，或两行文本 + 一条分数线形状），不能继续用斜线糊过去。

### 不能用 OMML 时的根号退路（按优先级）

1. **画出来的根式**：一条横线（`ops.polyline` 或 `axis_line`）+ 一个斜钩，宽度按被开方内容量；
   这是唯一"看起来真是根号"的做法，成本两三个形状；
2. **幂写法**：`(k/m)^(1/2)`，指数用 `ops.text_formula` 的真上标；
   可读、无歧义，但读者要多想一步；
3. **字符 `√`**：**不要用**。它没有横线，被 `score_layout` 判 `char-radical`，属于格式错误。

同理，分式不能用斜线糊过去（见上一节）。

## 原生公式：三条路都试过了（2026-12-06 实测）

目标：页面上要有**可编辑、可搜索**的原生公式（`m:oMath`）。

| 路径 | 结果 | 结论 |
|---|---|---|
| A. `inject_omml.py`（把 OMML 写进 slide XML） | 成功；某些 PowerPoint 版本 `Open` 直接 `DISP_E_EXCEPTION` | **可用，但必须 `--verify` 回开**，失败退富文本 |
| B. Word 公式对象 → 剪贴板 → 粘进 PPT 文本框 | `Word 14.0`：成功复制，粘进去是**文本**，`<m:oMath>` 计数 0 | 本机不可用 |
| C. 同上，但粘到幻灯片上 | 变成 **图片**（EMF/JPEG），`oMath` 为 0 | **禁止**：图片公式不可编辑、不可搜索，属于"假公式" |
| D. PowerPoint 自带命令 `CommandBars.ExecuteMso("EquationInsert")` | 三个相关命令全部报错，进不去公式编辑态 | 本机不可用 |

**判定（已更正）**：上一版结论"只有 A 可行"是**错的**——那次 B/C 是打在 **WPS** 上：
`Word.Application` 这个 ProgID 被 WPS 抢注（`Path` 指向 `Kingsoft\WPS Office`，
却自称 "Microsoft Word 14.0"）。绑到**真 Word 16**（`...\Microsoft Office\Root\Office16`）后：

- `OMaths.Add` + `BuildUp` 正常工作，剪贴板出现 **`MathML` / `MathML Presentation`**；
- 粘进 PowerPoint 文本框 → slide XML 里出现 `<m:oMath>`，**公式可编辑、可搜索**。

**顺序有讲究，两种 Word 相反**（都实测过）：

| 实现 | 正确顺序 |
|---|---|
| 真 Word 16 | 先 `Range.Text = 线性式` → `OMaths.Add(该范围)` → `BuildUp()` |
| WPS 冒充的 Word | 先 `OMaths.Add(空范围)` → 再写 `.Range.Text`（反过来会得到空公式区） |

**默认策略（更新）**：

1. **首选 `ops.equation(...)`**：真 Word 建式 → 剪贴板 → 粘贴，得到原生 OMML；
2. 批量注入或 Word 不可用时用 `inject_omml.py --verify`（写 XML，失败退 3）；
3. 最后退 `ops.text_formula()`（富文本真上下标，处处能打开）；
4. **永远不要**用图片或字符 `√` 充当公式。

**通用教训**：凡是要用 Office COM 的地方，先验 `Application.Path`——
`Name` 会撒谎，WPS 会用同样的 ProgID 和版本号应答。

## 图表的三个硬要求（用户 2026-12-07 提出）

1. **图标/图表要像 PPT/Excel 原生（或 Origin）**：数据图一律用原生图表
   （`drv.add_chart`，默认套 `style_chart`：微软雅黑、浅网格、无边框），
   或者 Origin 出的矢量图（`origin_figure.py`，EMF）。不要用形状拼凑数据图。
2. **轴上不许出现 markdown/LaTeX 残留**：`k_s`、`x^2`、`$v$`、`rac` 一律不许。
   轴标签要么纯文本，要么真下标（`ops.text_formula` / 公式对象）。
   `score_layout` 报 `chart-markdown`。
3. **缩放不能让轴线变细**：原生图表轴线固定 **1.0–1.25pt**
   （默认 0.75pt 在投影上基本看不见，已由 `style_chart` 兜住）；
   插入的矢量图若被缩到 **60% 以下**，`ops.origin_figure` 会告警——
   要么放大盒子，要么在 Origin 里加粗线条后重新导出。
