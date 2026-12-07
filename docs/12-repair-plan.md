# 全套修复计划（2026-12-06 汇总）

**进度**：R-01…R-17 已完成；R-18 由独立会话 `acadeck-demo-2` 执行中。


来源：`docs/11-principle-audit.md`（原则偏离）、`docs/10-todo-next.md`（能力缺口）、
本轮新增发现（WPS 抢注、夹具卫生、文档互相矛盾）。每条给出：现象 → 证据 → 修法 → 验收。

优先级：**P0 文档层（当天）** → **P1 COM 化（不写 XML）** → **P2 实时反馈** →
**P3 differ** → **P4 子代理协议** → **P5 重跑验收**。P2 是 P4/P5 的前置。

---

## P0 文档层：把互相矛盾的口径先统一

### R-01 【✅ 800d9e3】 `15-composable-blocks.md` 整章建立在 `compose_page.py` 之上
- 现象：第 3、4 节教 `--spec <page.json> --plan` 与 `--verify`，即"写规格→解算坐标→编译整页"。
- 证据：`15:43`、`15:91`、`15:103`；`assets/page-specs/*.json`（3 份现成规格）。
- 修法：把该章改写为"版式参考"（讲网格、锚点、密度），命令一律换成
  `page_session.py` 的锚点写法；`page-specs/` 移到 `docs/legacy/` 并从 SKILL 能力表摘除。
- 验收：`grep -rn "compose_page" skills/acadeck/SKILL.md references/*.md` 只剩"历史工具"一处说明。

### R-02 【✅ 800d9e3】 `13-subagent-prompts.md` 的工具清单过期
- 现象：给画图子代理的工具仍写 `add_effects.py`、`compose_page.py`。
- 证据：`13:153`。
- 修法：改为 `ppt_driver.py`（含 `add_chart`/`fit_text`/`strip_empty_placeholders`）、
  `ops.py`、`origin_figure.py`、`word_equation.py`、`page_session.py`。
- 验收：清单里每个脚本都存在且是当前推荐路径。

### R-03 【✅ 800d9e3】 `06:89` 说"阴影一律走 OOXML 后处理"
- 现象：与"不许写 XML"冲突；且阴影本来有 COM 接口（需实测确认）。
- 修法：先验证 `Shape.Shadow`（`Visible/Type/OffsetX/Blur`）能否做出所需效果：
  - 能 → 改为 COM，`add_effects.py` 降为离线抢救；
  - 不能 → 明确写成"唯一例外"，并在该节标注原因与 `--verify` 要求。
- 验收：`06` 的阴影小节给出实测结论与命令；若仍用 XML，必须写明"为什么没有 COM 路径"。

### R-04 【✅ 66a9789】 SKILL 自检说明仍列 `name_shapes`
- 现象：`SKILL:130` 的自检流程包含 `name_shapes.py`（离线改 XML）。
- 修法：随 R-05 一起改；若保留，必须标注"离线抢救，正常路径用 `Shape.Name`"。
- 验收：`selfcheck --help` 与 SKILL 描述一致。

### R-05 【✅ 800d9e3】 SKILL §10"只生成一次"与新流程对齐
- 现象：§10 讲"禁止重跑整份生成脚本"，与新写入的"逐页建、逐页看"是同一件事的两种说法。
- 修法：合并为一条：**建页一页一次（`page_session`），脚本只提供可复用函数**。
- 验收：SKILL 中不再出现互相打架的三种表述。

---

## P1 COM 化：凡 COM 能做的，不许改 XML

### R-06 【✅ 66a9789】 `name_shapes.py` → COM 改名
- 证据：`scripts/name_shapes.py` 两处 `writestr`；改名用 `Shape.Name` 即可。
- 修法：新增 `ppt_driver.rename_shapes(slide, mapping)`；`name_shapes.py` 改为调用它，
  XML 版保留为 `--offline` 抢救模式。自检里改用 COM 版。
- 验收：`test_native_contract` 增断言：改名后重开文件，名字仍在。

### R-07 【✅ 66a9789】 `add_effects.py` → COM 加动画/效果
- 证据：两处 `writestr`；`ppt_driver.add_effect` 已实现主要动画。
- 修法：能 COM 的效果（阴影/发光/柔化边缘）走 `Shape.Shadow/Glow/SoftEdge`；
  只有 COM 真做不到的（如自定义 `effectLst` 组合）才留 XML，并在文件头写明限制。
- 验收：`06`/`07` 里推荐的路径全部可执行，且 `add_effects` 不再是默认。

### R-08 【✅ 66a9789】 `template_flow._strip_slides_from_package` → COM 删页
- 证据：两处 `writestr`；`Slide.Delete()` 可用。
- 修法：改为 COM 循环删除；`open_skeleton` 内部同步替换。
- 验收：模板入库测试跑通，且包内 `slideN.xml` 连续无孤儿 rels。

### R-09 【✅ 66a9789】 Word/Office 绑定必须验 `Path`（WPS 陷阱）
- 现象：`Word.Application`（含 `.16`）在本机解析到 WPS，`Name`/`Version` 全部撒谎。
- 证据：`word_equation.real_word()` 的实测记录。
- 修法：抽出 `office_bind.py`：`bind_word(require="/Microsoft Office/")`、
  `bind_powerpoint(...)`，统一做路径校验；所有走 Office COM 的脚本改用它。
- 验收：`python scripts/office_bind.py --self-test` 打印两个应用的 `Name/Path/Version`，
  并在绑到 WPS 时返回非 0。

---

## P2 实时反馈：让 agent 看得见页面（P4/P5 的前置）

### R-10 【✅ 6c0ed04】 `driver.list_shapes(slide)`
- 现象：驱动无任何列元素的接口；`ops` 26 处绝对 `bbox`。
- 修法：返回 `Id / Name / Kind / bbox / text / size / bold`；`Shape.Id` 作稳定主键。
- 验收：`page_session.py query --json` 输出与渲染图逐元素对得上。

### R-11 【✅ 6c0ed04】 锚点摆放与回读
- 修法：`page_session` 增加 `--below/--right-of/--align/--width-fit`；
  每次放置后回读实际 bbox 写入 `build.log`。
- 验收：用锚点摆三个元素，`query` 显示三者互不重叠且对齐误差 ≤0.5pt。

### R-12 【✅ 6c0ed04】 `page_session.py check`：重叠/越界/边距
- 修法：离线读 `build.log` 的 bbox + COM 回读，报重叠、出画布、超安全边距。
- 验收：故意重叠两元素时返回非 0 并指出元素名。

---

## P3 differ（协议已有，实现为零）

### R-13 【✅ acc2262】 `snapshot_deck.py` + `diff_deck.py` + `diff_to_plan.py` ✅
- 修法：快照逐页逐元素记 `id/name/kind/bbox/文字指纹/样式指纹`；
  diff 输出增删改移四类，写 `diff.json` + `diff.md`；映射回 `plan.json` 的 `claim`。
- 验收（已达成）：`test_diff_deck.py` 造两页 deck、改第 1 页标题 + 挪第 2 页的图，diff 报出 `changed`(第 1 页 `#s1-title`) 与 `moved`(第 2 页 `fig-rig`, +40/-18pt)，配对方式 `by_id`；id 变 → `by_name`；id 与名字都变 → `by_position`；**42/42 通过**（离线）。

### R-14 【✅ acc2262】 接进 `18`/`19` 与 S6.5 ✅
- 修法：把 19 号的"未实现"标注删掉，换成命令与产物路径。
- 验收：S6.5 的文档步骤能被完整执行一遍。

---

## P4 子代理协议：一个逻辑页一个子代理

### R-15 【✅ 934d0d9】 SKILL 写死协议
- 修法：主 agent 只做美术指导与验收；**一个逻辑页一个页代理**
  （同一动画的多张物理页归同一代理）；示意图另派画图子代理。
  页代理任务书模板进 `13-subagent-prompts.md`：目标/主张/数据/版式与装饰/必须自评/必须回报困难。
- 验收：任务书模板能被直接复制使用，且包含上述六项。

### R-16 【✅ 934d0d9】 `build.log` 记 `agent`；`check_build_log` 验页代理
- 修法：`page_session --agent <id>` 写入每条动作；检查要求每页由同一代理完成、且非主 agent。
- 验收：伪造"两页两个代理"时检查失败；正常流程通过。

### R-17 【✅ 934d0d9】 页级验收线（不只终态）
- 修法：每页验收：是否说清一个主张、图是否支撑主张、有无多余元素，
  由页代理自评 + 主 agent 复核，写进 `build.log` 的 `review` 事件。
- 验收：抽 3 页复核，结论与 `check_build_log` 记录一致。

---

## P5 重跑验收

### R-18 【🔄 acadeck-demo-2 运行中】 让 `acadeck-demo-1` 按新协议重跑
- 验收：`check_build_log` 每页 `looked` 且代理唯一；`probe_style` 装饰 established、
  节奏 in-band；无 XML 后处理痕迹（`grep -c writestr` 不新增）；原生公式 ≥1 页。

---

## 已完成（不再排期，供对照）

| 项 | 状态 |
|---|---|
| 窗口/进程卫生（仓库内 deck 收工即关；Origin 强制退出） | ✅ |
| 夹具隐藏窗口 + 页面自带说明 + 换掉难看样图 | ✅ |
| 文字饱满度（body-grey / title-grey / low-bold-ratio） | ✅ |
| 装饰白名单动词（deco_band / title_rule / subtitle_block） | ✅ |
| 原生图表多序列 + 同进程多张 | ✅ |
| Origin 出图（EMF）+ 进程卫生 | ✅ |
| 原生公式走真 Word（`ops.equation`），inject_omml 降级 | ✅ |
| 19 号标注"未实现" | ✅ 已删除（R-14：换成真实命令与产物路径） |
| SKILL 口径统一（批量/逐页） | ✅ 部分（R-05 待收尾） |
| R-04 自检里的命名检查走 COM（`Shape.Name`），无 PowerPoint 才退 `--offline` | ✅ |
| R-06 `name_shapes.py` 默认 COM 改名（`ppt_driver.rename_shapes`），XML 版退 `--offline` | ✅ 改名重开仍在（契约测试） |
| R-07 `add_effects.py` 默认 COM 阴影/发光/柔边；参数与参考件逐位一致，XML 只做抢救 | ✅ |
| R-08 `template_flow` 删页走 `Slide.Delete`（倒序）+ 包校验；多母版模板自动退回 XML | ✅ 单母版走 COM；多母版剪设计 → 回退并写明原因 |
| R-09 `office_bind.py`：Word/PowerPoint 一律验 `Path`，WPS 抢注时非 0 | ✅ `--self-test` |
