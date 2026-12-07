# 待补清单（来自 2026-12-06 评审）

> 顺序按依赖排：A、C 是 D 的前置；B 独立，可并行。

## A. 实时反馈：元素 id、锚点、摆后回读

**问题**：`ops` 里 26 处都是绝对 `bbox`，agent 看不见页面上已有什么，坐标靠心算；
驱动**没有任何列出元素的接口**（没有 `list_shapes`）。没有反馈回路，逐页做也做不好。

- [ ] `PowerPointDriver.list_shapes(slide)`：返回每个元素的
      `Id / Name / Kind / bbox / text / font size / bold`（COM 的 `Shape.Id` 在文件内稳定）
- [ ] `page_session.py query [--json]`：把上一项暴露成命令
- [ ] 锚点摆放：`--below #id`、`--right-of #id`、`--align left|right|top|bottom #id`、
      `--width-fit`（按同页已有元素推宽度），**坐标由锚点推出来，不由 agent 猜**
- [ ] 摆后回读：每次放置后自动读回实际 bbox 写入 `build.log`；
      `page_session.py check` 报重叠、越界、超出安全边距
- [ ] `ops` 的 `bbox` 参数保留（兼容），但文档一律先教锚点写法

## B. PPT differ（✅ 2026-12-06 落地）

**协议**：`19-diff-and-history.md` 的"用户改完 → 出差异 → 按差异改计划"已实现，
全程离线（读 XML，不开 PowerPoint，不写 deck）。

- [x] `snapshot_deck.py`：逐页逐元素记 `id / name / kind / bbox(pt) / 文字 sha1 / 样式 sha1`
      → `snapshot.json`（顶层记页数、画布、文件 sha256、生成时间）
- [x] `diff_deck.py`：比对两份快照 → `added` / `removed` / `moved` / `changed` 四类，
      每条带页号、id、名字与 `from → to`；配对方式 `by_id` / `by_name` / `by_position` 标在结果里
- [x] 映射回计划：`diff_to_plan.py` 指出要改的逻辑页与可能过期的 `claim`（**不写** `plan.json`）
- [x] 接进 `18-native-roundtrip.md`（S6.5 三步）、`19-diff-and-history.md`（§7 三条命令）、`SKILL.md` S6.5 行
- [x] 回归：`test_diff_deck.py` **42/42**（离线）已进 `run_tests.py --group offline`

## C. 子代理协议（把"逐页花心思"变成硬要求）

**粒度**：**一个逻辑页一个子代理**。一个逻辑页可以含多张物理页（同一动画的
平滑过渡、同一张图的三个状态），这些必须由**同一个**子代理完成——它们是强关联元素。

- [ ] SKILL 写死协议：主 agent 只做美术指导与验收；每页一个页代理；
      示意图/复杂图单独派画图子代理（草图 → 渲染 → 对照案例 → 再改）
- [ ] 页代理任务书模板：本页目标 / 主张 / 数据 / 允许的版式与装饰 /
      必须渲染并自评 / 必须回报"哪里做不到"
- [ ] `build.log` 每个动作记 `agent` 字段；
      `check_build_log.py` 要求**每页由同一个页代理完成**，且页代理不是主 agent
- [ ] 验收线增加"页级内容"项：该页有没有说清一个主张、图是否支撑主张、
      有没有多余元素（终态指标 + 页级指标都要）

## D. 按新协议重跑 demo

- [ ] 让 `acadeck-demo-1` 用 A–C 的产物重跑同一份任务书
- [ ] 验收：`check_build_log` 每页 `looked` 且页代理唯一；
      `probe_style` 装饰 established、节奏 in-band；无 XML 后处理痕迹
