# 架构与数据流

> 本文件回答：这套 skill 由什么组成、数据怎么流动、每个部件为什么这样切。
> 具体的"用哪条原生通道"由 [`03-native-authoring-routes.md`](03-native-authoring-routes.md) 的实测结论决定，本文件只定义接口，不锁实现。

---

## 1. 一条贯穿始终的主线

```
论文/素材 ──▶ brief.json ──▶ design_spec ──▶ outline.md ──▶ plan.json ──▶ deck.pptx ──▶ 交付
              (S0)          (S1)            (S2/S2R)       (S4)          (S3/S5/S6)
                                                                          ▲
                                                              (S7 审核) ──┘ (S8 润色)
```

**关键设计：每个箭头的产物都是文件，不是对话。**

理由三条：

1. 长会话必然遗忘 —— 只有落盘的东西才是可靠的上下文。
2. 子代理无法读取主 agent 的对话 —— 它们只能读文件。审核、润色、素材制作都要交给子代理。
3. 出错时能定位到**哪一层**坏了，而不是"整体重做"。

---

## 2. 部件职责（一个部件只做一件事）

| 部件 | 输入 | 输出 | 不做什么 |
|---|---|---|---|
| `references/00-requirements-intake.md` | 用户口述 | `brief.json` | 不设计、不写作 |
| `references/01/02-color-and-templates` | `brief.json` | `design_spec.md`、`theme.json` | 不写内容 |
| `references/03-outline-design.md` | `brief.json` | `outline.md` | 不排版、不做动画 |
| `references/04-outline-review.md` | `outline.md` + `brief.md` | `outline-review.md` | 不改稿 |
| `references/05-pagination-and-motion.md` | `outline.md` | `plan.json` | 不生成 PPT |
| `references/06-figures-and-formulas.md` | `plan.json` | `assets/`、`formulas.json` | 不管页面布局 |
| `references/07-elements-and-continuity.md` | `plan.json` + `design_spec` | 修改 `deck.pptx` | 不改大纲、不改 plan 结构 |
| `references/08-review-visual.md` | `deck.pptx` + `plan.json` | `visual-review.md` | 不修 |
| `references/09-language-polish.md` | `text-dump.md` | `polish-log.md` + 最终 `deck.pptx` | 不改技术含义 |

**硬规则 · 单向数据流**：下游可以报错打回上游，但不能**就地修改**上游产物。要把 `plan.json` 改掉，必须回 S4 并重跑 `verify_plan.py`。

---

## 3. 四层技术栈

```
┌─────────────────────────────────────────────┐
│ L4 编排层  SKILL.md 路由 + 阶段手册            │  决定"下一步做什么"
├─────────────────────────────────────────────┤
│ L3 语义层  brief/design_spec/outline/plan     │  决定"要什么"
├─────────────────────────────────────────────┤
│ L2 生成层  原生驱动(COM) / OOXML 写入         │  决定"怎么落到文件"
├─────────────────────────────────────────────┤
│ L1 词表层  data/*.json + verify_*.py          │  决定"写得对不对"
└─────────────────────────────────────────────┘
```

**硬规则 · L2 不猜 L1**：生成层永远不会"看着差不多就写"。任何 `presetID`、`transition`、`filter` 必须先在 L1 查表；查不到就抛错。

这就是本项目与"让 AI 直接写 XML"的根本区别：**词汇表是数据，不是记忆。**

---

## 4. 为什么不用现成的库来"建"PPT

| 候选 | 结论 | 原因 |
|---|---|---|
| **python-pptx** | 只读不写 | 无动画 API；建文本框与占位符的度量靠猜；`add_movie` 会删掉整段 `p:timing`。**用它建对象 = P5 痛点复发** |
| **pptxgenjs** | 不用 | 4.0.1 无动画 API；颜色 / 阴影 / 图表有多处"静默损坏"陷阱 |
| **HTML → 截图贴图** | **禁止** | 产物不可编辑，正是用户点名的 P5 |
| **Aspose.Slides** | 备选 | 有正式动画 API，但商业授权；作为**无 Office 机器**的降级选项 |
| **直接 OOXML** | 主路线之一 | 完全可控、CI 可跑；代价是文本框度量与占位符继承要自己算 |
| **原生 COM（仅真 PowerPoint）** | 主路线 | 对象由 Office 自己创建 → 可编辑性最好。**WPS 不可用**（静默丢动画 + 保存崩溃，见 §7） |

**设计取舍**：主路线用"原生优先"，OOXML 作为**后处理精修**（渐变、裁剪、`a14:m` 公式、`p159:morph` 显式配对）。两者组合见 `03-native-authoring-routes.md`。

---

## 5. 三个"必须自动"的环节

用户点名"反馈缓慢、渲染错误多"，所以这三件事不能靠人肉：

| 环节 | 工具 | 拦什么 |
|---|---|---|
| **结构校验** | `verify_deck.py` | 悬空动画引用、词表外效果、重叠、画布外残留、小字、emoji、元话语 |
| **计划校验** | `verify_plan.py` | 命名前缀、配对、可见度、页码规则、密度、Morph 占比 |
| **公式校验** | `latex_to_omml.py --self-test` | 8 类常见结构（分式/积分/上下标/根式/求和）能否正确转换 |

三者都是**纯静态**的：不需要打开 PowerPoint，可在 CI 里跑。这保证了"反馈快"——改一页 3 秒出结论，而不是等一次全篇渲染。

---

## 6. 审核为什么必须是独立子代理

**硬规则**：S2R（大纲审核）与 S7（视觉审核）**不能由作者自己执行**。

理由：

1. 作者已经知道"我想表达什么"，会替自己的稿子脑补。审核要的是**观众视角**。
2. 子代理读的是文件，不是对话历史 —— 逼着我们保持"产物自洽"，这正是 10 秒测试要的东西。
3. 审核结论要能打回，所以必须是**独立可追溯的报告**（`outline-review.md` / `visual-review.md`），而不是散落在对话里的意见。

---

## 7. 主路线（已实测确定）与降级链

**结论：COM 建骨架 + OOXML 精修。**

依据是本机实跑（PowerPoint 16.0 Build 14326 + pywin32）：

| 验证项 | 结果 |
|---|---|
| 原生文本框 | 产出 `txBox="1"` + `<a:ea>`（微软雅黑）+ `<a:latin>` + `<a:solidFill>` + `<a:bodyPr wrap>`，python-pptx 双向可读 |
| 原生动画 | `MainSequence.AddEffect` 三次（Appear/Fly/Fade，触发 1/2/3）→ `<p:timing>` 内 mainSeq + 3 个 `p:par` |
| 原生 Morph | `EntryEffect = ppEffectMorphByObject = **3954**`（3774 被拒）→ `<p159:morph option="byObject"/>`，与参考件写法逐字一致 |
| 混合两步 | COM 建 → OOXML 加渐变/`srcRect`/`p:ext` → **PowerPoint 打开无修复提示**，`p:cNvPr` 与 `p:cTn` 的 id 全部不变 |
| 进程卫生 | 运行前后均无孤儿 `POWERPNT.EXE` |

**为什么是"混合"而不是二选一**：

- 纯 COM 做不了渐变角度微调、图片精确裁剪、`a14:m` 公式注入、`p159:morph` 显式配对 —— 这些没有 COM 接口。
- 纯 OOXML 做不了 `txBox="1"` 的原生度量与占位符继承 —— 这正是用户点名的问题。
- 两者**按顺序叠加**（COM → SaveAs → 解包改 → 重打包）已验证不互相破坏，因为 COM 已经把所有 id 定稳了。

**精修的边界（硬规则）**：只做加法。可改填充/加 `srcRect`/追加 `ext`；**不可**增删形状、改 `cNvPr@id`、重排 `cTn@id`、动 `p:timing` 树结构。

### 降级链

**硬规则 · 每次降级都要记账**：降级不是静默的，必须在报告里写明"丢了哪项能力"。

```
真 PowerPoint COM 可用（POWERPNT.EXE /Automation + Path 校验）
  ├─ 是 → COM 建骨架 + OOXML 精修（主路线）
  └─ 否 → 纯 OOXML（能力全，但文本框度量与占位符继承要自算）
            └─ 否 → Aspose.Slides（商业授权，有正式动画 API）
                      └─ 否 → 只能交 PDF + 讲稿（明确告知用户）
```

**WPS COM 不在降级链里 —— 它是陷阱，不是备选。** 实测：WPS 劫持了
`PowerPoint.Application` 这个 ProgID 并冒充 `Name="Microsoft PowerPoint"`；
在其上调用 `AddEffect` 会**返回成功但静默丢弃动画**，随后 `SaveAs` 必崩
（固定产出 17358 字节坏 zip）。详见 `03-native-authoring-routes.md` §2。

**Office.js Add-in 也不可用**：本机 API 面对动画与切换为 0，且需自建 manifest + HTTPS + sideload，
成本高而无收益。

各层的实测缺口与报错原文见 `03-native-authoring-routes.md`。

---

## 8. 目录即契约

```
work/                       ← 运行期，每阶段产物
├─ brief.{md,json}          S0
├─ design_spec.md            S1
├─ theme.json                S1
├─ outline.md                S2
├─ outline-review.md         S2R
├─ plan.json                 S4   ★ 单一事实源
├─ assets/                   S5
├─ formulas.json             S5
├─ deck.pptx                 S3/S6（同一个文件增量改）
├─ iterations.md             S6
├─ visual-review.md          S7
├─ text-dump.md              S8
└─ polish-log.md             S8
```

**硬规则**：`work/` 里每个文件都有唯一属主阶段。别的阶段只读不写（审核报告除外，它由审核子代理写）。
