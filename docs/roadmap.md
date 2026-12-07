# 进度与验收路线

> 状态随时更新。**只有"验收证据"一栏有实跑输出，才算完成。**
> 图例：✅ 完成 / 🟡 部分 / ⬜ 未开始 / ⛔ 阻塞

最后更新：2026-11-30

---

## 一、阶段手册（skill 的 `references/`）

| 阶段 | 文件 | 状态 | 验收证据 |
|---|---|---|---|
| S0 需求记录 | `00-requirements-intake.md` | ✅ | `brief.json` schema + 确认门 5 条 |
| S1 配色模板 | `01-color-and-templates.md` | ✅ | 9 条模板来源（含许可证结论）+ 15 条 B站笔记 + R1–R18 版式规则 |
| S1 配色理论 | `02-academic-color-theory.md` | ✅ | 10 条铁律 + 证据分层 + 禁用清单；每条带出处 |
| S2 大纲 | `03-outline-design.md` | ✅ | 三步法 + 页数分配 + 自检 8 条 |
| S2R 大纲审核 | `04-outline-review.md` | ✅ | S1–S10 十项 + 输出格式 + 误判自查 |
| S3 原生创作 | `11-native-build-and-toc.md` | ✅ | 365 行；含多稿并行、WPS 隔离、模板归一 |
| S4 分页动效 | `05-pagination-and-motion.md` | ✅ | 五种 Morph 套路 + `plan.json` schema + 4 条实现纪律 |
| S5 素材公式 | `06-figures-and-formulas.md` | ✅ | 四条技术路线 + OMML 流水线 + 标注规范 |
| S6 页面形式 | `07-elements-and-continuity.md` | ✅ | 13 种形式判定表 + 元素替代表 + 多轮迭代表 |
| S6 可拼接积木 | `15-composable-blocks.md` | ✅ | 16 个积木 + 12 列网格 + 7 条组装纪律 + 可跑解算器 |
| S7 视觉审核 | `08-review-visual.md` | ✅ | R1–R9 + 1280×720 降采样判定法 |
| S8 润色收官 | `09-language-polish.md` | ✅ | 张扬词替换表 + 渐变四用四禁 + 收官 15 条 |
| 子代理派活 | `13-subagent-prompts.md` | ✅ | S2R/S5/S6/S7/S8 五份可复制提示词 + 派活纪律 6 条 |
| 素材/示意图子代理 | `17-material-and-figures-subagent.md` | ✅ | 四个死因 + 五步画法 + 12 条验收清单 |
| 词表手册 | `10-animation-vocabulary.md` | ✅ | 36KB；含 §5 方向位掩码与静默失败警告；10 个 xml 块全部可解析 |

## 二、数据（`data/`）

| 文件 | 状态 | 实测内容 |
|---|---|---|
| `animation_presets.json` | ✅ | 203 条（entr 53 / emph 33 / path 64 / exit 53）；251 条记录 **100% verified**；`name_zh` 158 条，其余 null 而非编造；`subtype_rule` 已补（bitmask 2 / fixed 162 / unknown 39，unknown 如实标注） |
| `transitions.json` | ✅ | 48 条；ISO 内 16 / 扩展 32；命名空间 p:16、p14:20、p15:11、p159:1 |
| `filter_vocabulary.json` | ✅ | 18 条 filter，15 个 base token；`fade` 占参考件 36 次 |
| `palettes.json` | ✅ | 8 套；`check_palettes.py` 通过 8/0，正文 16.4–19.0:1，24 条渐变 ΔL 0.009–0.132；默认推荐 `acad-cupt-hall` |
| `reference_tokens.json` | ✅ | 1739 行，37KB，从参考件逆出的排版令牌 |

## 三、脚本（`scripts/`）

| 脚本 | 状态 | 验收证据 |
|---|---|---|
| `latex_to_omml.py` | ✅ | 自测 **8/8 通过**（分式/积分/上下标/根式/求和）；复用 `MML2OMML.XSL` |
| `verify_deck.py` | ✅ | 在 52 页参考件上 **0 阻塞 / 16 警告 / 50 信息**；修掉 4 个真实误判（见下） |
| `verify_plan.py` | ✅ | 正例 0 错 0 警；构造 5 处违规全部捕获 |
| `probe_deck.py` | 🟡 | 已由 deck-forensics 产出，待与其报告一并验收 |
| `build_vocab.py` | ✅ | 幂等重建三份词表；`--check` 与源码一致 |
| `verify_vocab.py` | ✅ | **78 项全过**（表自洽 + 参考件交叉验证 + 手册一致性） |
| `check_palettes.py` | ✅ | 正例 8/8；负向测试（坏 hex/紫蓝渐变/stops 不递增/谎报对比度）逐条报错并 EXIT=1 |
| `demo_deck.py` | ✅ | **8 页**原生演示件（含 2 页由积木组装），`verify_deck` 0 阻塞；含 BGR、形状文字色两个坑的解法 |
| `test_native_contract.py` | ✅ | 驱动契约回归测试 **10/10**（autofit 保尺寸、FADE/CUT 落地、连续会话、不依赖 Active、租约释放） |
| `ops.py` | ✅ | 9 个打包操作（图片填充/引线标注/三线表/头条数字/图例/底座/轴线/轮廓状态/标 Morph），供 agent 直接调用 |
| `test_ops.py` | ✅ | 操作层 COM 测试 12/12（形状存在、命名合法、XML 落地） |
| `plan_from_deck.py` | ✅ | 从成品反推 plan（按"页码只在逻辑页首张"恢复），并报默认名债务；实测把 p08 的阻塞清零 |
| `score_layout.py` | ✅ | 排版评分器：14 条规则 → 100 分制 + 建议；在 demo(91) 与 p08(93) 上校准，修掉 3 类误报 |
| `deck_ops.py` | ✅ | 页面级交互：建空页/克隆/移序/交换/删除，只用 PowerPoint |
| `template_scan.py` | ✅ | 离线扫模板：16:9? 占位符? 母版装饰? 四级判定 |
| `reconcile_deck.py` | ✅ | 对账用户改动：实测改字/改尺寸/删形状/删页均识别；正例 3/3 |
| `snapshot_deck.py` | ✅ | 离线快照：逐页逐元素记 id/名字/类型/bbox(pt)/文字与样式 sha1；不依赖 PowerPoint、不写 deck |
| `diff_deck.py` | ✅ | 快照差异：增/删/移/改四类 + 配对方式（by_id/by_name/by_position）；实测「改标题 + 挪图」2/2 命中且页号正确 |
| `diff_to_plan.py` | ✅ | 映射回计划：定位逻辑页、标可能过期的 claim、给逐条建议；实测运行前后 plan.json sha256 不变 |
| `test_diff_deck.py` | ✅ | S6.5 回灌回归 **42/42**（离线）：两页夹具 + 三种配对变体 + 页增删/无几何/超距移动等边界 |
| `ppt_lockd.py` | ✅ | 跨会话锁：原子创建 + 心跳 + 陈旧回收；实测互斥与驱动集成均通过 |
| `compose_page.py` | ✅ | 积木解算 + 校验 + 绘制；正例 3/3 通过，负例（超块数/双强调/重叠/越界）逐条命中 |
| `learn_from_video.py` | ✅ | yt-dlp + cv2 抽帧 + 联系表；实测 BV1N34y1D7vX 4 分钟 → 12 帧一张图通读 |
| `com_smoke.py` / `ppt_driver.py` | ✅ | COM 全链路通过（含 Morph=3954 与混合两步）；驱动库 43KB，含 WpsDriver 与 verify_pptx |
| `build_icons.py` / `icon_pick.py` | ✅ | 93 图标全部 free+solid；中文检索与角色推荐可用 |
| `dump_text.py` | ✅ | 187 行，导出全篇文本供 S8 润色 |

## 四、开发者文档（`docs/`）

| 文件 | 状态 | 说明 |
|---|---|---|
| `00-master-plan.md` | ✅ | 需求唯一权威，含八阶段、十项审核、元要求 |
| `02-naming-and-conventions.md` | ✅ | 目录职责 + 命名 + 术语表 + 引用规范 |
| `03-native-authoring-routes.md` | ✅ | 36KB 选型报告；含 WPS 劫持 ProgID、Morph=3954、srcRect 静默丢弃、57ms/页 等实测 |
| `reference-deck-analysis.md` | ✅ | 1015 行，含 3D 结论更正 |
| `reference-motion-trace.md` | ✅ | 28KB，逐页 timing/morph 追踪 |
| `01-architecture.md` | ✅ | 171 行，COM+OOXML 双层与 WPS 排除 |
| `README.md`（仓库根） | ✅ | 155 行；干净克隆可跑通 smoke test（实测） |

---

## 五、已解决的关键技术问题（有实证）

| # | 问题 | 结论 | 证据 |
|---|---|---|---|
| T1 | 公式怎么做到"渲染正确且可编辑" | LaTeX → MathML → `MML2OMML.XSL` → OMML → 包进 `a14:m` | 参考件 13 页 81 个原生 OMML；本机 XSL 存在；脚本自测 8/8 |
| T2 | 公式文本框为什么会错位 | 必须 `wrap="none"` + `spAutoFit`，且单独成框 | 参考件 `<a:bodyPr wrap="none" ...><a:spAutoFit/>` |
| T3 | "立体装置图"怎么做 | 原生 3D 模型：`am3d:model` + `.glb`（glTF2），**效果验收必须用真实放映端** | 参考件 slide15–18 共 2 个 glb（真实 glTF2，36 顶点薄板）、6 个 `am3d:model`、每页带 `am3d:raster` 降级图；WPS 实测渲染正常 |
| T4 | Morph 的真实 XML 形态 | `mc:AlternateContent/mc:Choice[Requires=p159]/p:transition/p159:morph option="byObject"` + `mc:Fallback`→`p:fade` | 参考件 52 页一致 |
| T5 | Morph 退场怎么做 | 把对象平移到画布外，**不要删除** | 参考件实测存在 x=13.46in 与 x=-8.35in 的对象 |
| T6 | 方向型动画的 subtype | **位掩码**：wipe up=1, right=2, down=4, left=8 | 参考件 `entr|22|1/2/4/8` 与 filter `wipe(up/right/down/left)` 一一对应 |
| T7 | 为什么校验器会误报多切换 | `mc:Fallback` 里还有一份 `p:transition`，必须只取 Choice | 实测：修正前 52 页全报，修正后 0 报 |
| T8 | 动画可指向组合 | `spTgt/@spid` 可以是 `p:grpSp`，其 `cNvPr` 在 `nvGrpSpPr` 内 | 实测 slide20 spid=50 是组，修正前误报 dangling |

## 六、待决策（阻塞后续）

| # | 决策 | 备选 | 依赖 |
|---|---|---|---|
| D1 | 原生创作主路线 | ✅ **已定**：COM（POWERPNT.EXE /Automation + Path 校验）建骨架 + OOXML 只做加法精修 | 实测五条路线 |
| D2 | 降级链顺序 | ✅ **已定**：COM → 纯 OOXML → Aspose → PDF。**WPS 与 Office.js 均出局** | 实测 |
| D3 | 模板策略 | 自建母版 / 改造学术模板 / 导入用户 VI | palette-research + deck-forensics |
| D4 | 是否引入 3D 模型工作流 | 是（效果最好，但需 Blender 且旧版不兼容）/ 否（2.5D 形状） | 用户机器 PowerPoint 版本 |

## 七、阶段验收（端到端）

| # | 验收 | 状态 |
|---|---|---|
| A1 | 对一份真实论文产出完整 PPT，不中途要人接手 | 🟡 机制已通（见 §九 演示件），尚未跑真实论文 |
| A2 | 视觉与 `pt(1).pptx` 同级 | 🟡 机制已复刻（同锚点/morph 形态/单强调色/**9 类骨架轮换**）；仍待与参考件并排目视评分 |
| A3 | 无 emoji / 无方框堆砌 / 无 AI 味配色（自动扫描） | 🟡 `verify_deck.py` 已能扫 emoji 与元话语 |
| A4 | 每页 ≤10 秒可读；无重叠；无过小字号 | 🟡 静态部分已实现，10 秒测试需人工/子代理 |
| A5 | 动画与切换可播放、可回读、无修复提示 | 🟡 演示件已验：全页 morph、PowerPoint 无修复提示、python-pptx 可读 |
| A6 | PowerPoint 中完全可编辑 | ⬜ 依赖 D1 |
| A7 | 词表可校验、有出处、不降级 | 🟡 已可校验，缺位掩码 |
| A8 | `git clone` 后按 README 能跑通 smoke test | ✅ 实测通过（vocab 84/84 + OMML 8/8） |

---

## 八、下一步（按优先级）

1. **收 native-bridge 报告** → 立刻定 D1/D2 → 写 `03-native-authoring-routes.md` + `11-native-build-and-toc.md`（解锁 S3）。
2. 收 deck-forensics → `reference_tokens.json` 成为 S1/S6 的视觉参数来源。
3. 收 palette-research → 补 `01`/`02`，跑 `check_palettes.py`。
4. 收 anim-vocab 增量 → 补位掩码 → `10` 定稿。
5. 写 `dump_text.py`、`probe_deck.py` 验收、`README.md`。
6. 端到端跑一遍 A1–A8。

## 九、端到端演示件（`output/demo.pptx`）

`scripts/demo_deck.py` 用原生通道现建 5 页，用来证明"机制复刻"成立：

| 验证项 | 结果 |
|---|---|
| 页数与画布 | 5 页，12192000×6858000 EMU（16:9） |
| 原生对象 | `<p:sp>` + `txBox="1"` + `a:bodyPr`；`a:ea=微软雅黑`、`a:latin=Arial` |
| 切换 | 5/5 页 `p159:morph option="byObject"` + `mc:Fallback` 的 `p:fade` |
| 静态校验 | `verify_deck.py` → **0 阻塞 / 0 警告 / 0 信息** |
| 可编辑性 | python-pptx 可读；对象均为 PowerPoint 亲手创建 |

**它刻意复刻的是机制而非内容**：白底 + 单一 `C00000` + 五条硬锚点 + 每页两块同参数半透明圆角块 +
一个逻辑页拆成两张物理页（`2.0` 全景 → `2.1` 同对象放大），靠 Morph 连成一段推镜。

过程中被自己的校验器抓到两个真问题并修掉，正好演示了迭代闭环：
1. 封面 44pt 标题折行后压到副标题（31% 重叠）→ 调整框高与副标题位置；
2. `→` 被 emoji 规则误判 → 把正则收窄到 emoji 呈现区，不再误伤箭头与数学符号（`→ ↑ ≤ ±` 均放行）。

## 当前状态（2026-12-01 03:5x）

### 已完成的能力面

| 层 | 内容 |
|---|---|
| 原语 | `ppt_driver`（窗口常显、租约单写者、页码域、动画清空带断言、单页渲染） |
| 操作 | `ops.py` 14 个动词（图片填充/引线/三线表/KPI/图例/底座/轴线/轮廓状态/标 Morph/形态步进/图片轮播/列表揭示/柱图/坐标框/折线/富文本公式） |
| 检查 | `verify_deck` / `verify_plan` / `score_layout`（含 fake-math、双页码、灰小字、分布均匀、字号近似）/ `probe_deck` / `check_copy` / `check_findings` |
| 入口 | `selfcheck.py`（一条命令 6 项）、`render_pages.py`（逐页图 + 联系表） |
| 流程 | S0–S8 + S6.5 回灌 + **S7.5 视觉核验**（独立上下文评审者）+ 文字检查 |

### 实跑记录

| 轮次 | 产物 | 自检 | 评审 |
|---|---|---|---|
| tester-2 | 单摆（12 页） | 96 分（旧判据） | — |
| builder-3 | 转动惯量三法（12 页） | 0 block / 1 warn，**88 分** | R1 8 条全修，R2 复核 5/8 |
| builder-4 | 手机测 g（12 页） | 0 block / 6 warn，**84 分**，copy 0 warn | 12 条修 11 条 |
| builder-5 | 手机测 g（同题复测） | 进行中 | — |

### 已知未解决（按风险排序）

1. `inject_omml.py` 产出的 deck 在部分 PowerPoint 版本打不开（已加 `--verify` 拦截 + `text_formula` 退路，但真因未定位）；
2. `morph-between-unrelated` 仍会对"没给对象命名"的合法 Morph 报 warn——这是提醒不是误判，但噪声偏多；
3. `v6 图`、`v7 表`、`v9 对齐` 三类视觉问题只有案例图，没有自动检查（只能靠评审者看）；
4. 子代理深度限制：S7.5 只能由主 agent 派兄弟 agent，不能在构建者内部闭环。
