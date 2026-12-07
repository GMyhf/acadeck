# 原则偏离审计（2026-12-06）

用户要求：对照「之前的计划」「SKILL 里写的话」「实际实现」，找出**所有**偏离，
不是只认已经被指出的那一条。下面每条都给证据（文件:行）与处置判断。

## 偏离 1：把"写 XML 再集中处理"制度化成了后处理路线 ★严重

| 证据 | 内容 |
|---|---|
| `SKILL.md:238` | 能力表里把 `add_effects.py`/`inject_omml.py`/`name_shapes.py` 列为"**后处理**：原语做不了的事" |
| `scripts/add_effects.py` | 直接 `writestr` 改包（2 处写包） |
| `scripts/inject_omml.py` | 同上（2 处） |
| `scripts/name_shapes.py` | 同上（2 处），且被写进 `selfcheck` 的固定流程（`SKILL.md:130`） |
| `scripts/template_flow.py` | `_strip_slides_from_package` 直接改包（2 处） |

**判断**：与"不许写 XML 集中编译"直接冲突。但要区分两种：

- `inject_omml`：**本机实测** Word 剪贴板路径给的是文本或图片，PowerPoint 的
  `EquationInsert` 命令报错，所以只有写 XML 这一条能拿到 `m:oMath`
  （详见 `06-figures-and-formulas.md` 的实测表）。保留，但降级为
  "需要可编辑公式时的选项，`--verify` 回开，失败退 `text_formula`"，不得作为默认路径；
- `name_shapes` / `add_effects` / `_strip_slides_from_package`：COM 完全能做
  （改名 `Shape.Name`、加动画 `AddEffect`、删页 `Slide.Delete`）——**改为 COM 实现**，
  XML 版本删除或标记为"离线抢救用"。

## 偏离 2：`compose_page.py` + `page-specs` = 规格驱动的整页编译 ★严重

| 证据 | 内容 |
|---|---|
| `scripts/compose_page.py` | "Resolve a page spec built from composable blocks into absolute geometry"；`--spec → --plan → --draw` |
| `assets/page-specs/*.json` | 已经有三份现成页规格 |
| `SKILL.md:236` | 把它列为"版式积木：需要按 12 栏算坐标时" |
| `SKILL.md:279` | 推荐 `compose_page.py --spec ... --verify` |
| `SKILL.md:261` | **同页**又写"`compose_page.py --draw` 只是测试探针，不在生产流程里" |

**判断**：这就是传统"写配置 → 编译页面"的路子。而且 SKILL 自相矛盾。
处置：从能力表与自检清单里摘掉，移到 `docs/` 当历史工具；页面一律用
`page_session.py` 逐页做。

## 偏离 3：模板入口仍是"删光示例页再重建" ★中

| 证据 | 内容 |
|---|---|
| `references/16-template-intake.md:3,28-30` | 开头就教 `open_skeleton`（删光示例页 → 重排母版 → 逐页填） |
| `SKILL.md:216`、`docs/04 §9` | 新写的路线是"`open_template` → `list_example_pages` → `clone_page` → `replace_text`" |

**判断**：两条路线并存且**首页教的是旧路线**。处置：16 号改成"实例页替换优先，
`open_skeleton` 只在模板与内容完全不匹配时用"，与 SKILL 对齐。

## 偏离 4：没有实时反馈，坐标全靠猜 ★严重

| 证据 | 内容 |
|---|---|
| `grep "def list_shapes"` | 驱动里**不存在** |
| `grep -c bbox ops.py` | 26 处，全部绝对坐标 |
| `probe_deck.py` / `score_layout.py` | 只能**事后**离线读 XML |

**判断**：技能看不见"页面上已有什么"，与"像人一样在 PPT 里改"矛盾。
处置：见 `docs/10-todo-next.md` A 项。

## 偏离 5：differ 只有文档没有实现 ★中

| 证据 | 内容 |
|---|---|
| `references/19-diff-and-history.md` | 完整的差异协议 |
| `ls scripts/ \| grep diff` | **空** |

**判断**：文档承诺了实现不存在的能力。处置：见待补 B 项；在实现之前，
19 号开头必须标注"当前未实现，需手工比对"。

## 偏离 6：没有"每页一个子代理"的协议 ★严重

| 证据 | 内容 |
|---|---|
| `SKILL.md` | 只提 S2R 大纲评审、S7.5 视觉评审两个子代理；**建页没有子代理** |
| `check_build_log.py` | 有 `build.log`，但没有 `agent` 字段，无法验证"这页是谁做的" |

**判断**：与"每页都要花心思、由一个只对这一页负责的代理完成"矛盾。
处置：见待补 C 项。

## 偏离 7：SKILL 内部措辞互相打架 ★轻

| 证据 | 内容 |
|---|---|
| `SKILL.md:60` | S3 写"**逐页交互，没有批量构建**" |
| `SKILL.md:142` | "批量脚本允许，批量交付不行" |
| `SKILL.md:248` | "没有'批量构建'这一步（结构约束）" |

**判断**：三处口径不同（禁止 / 允许脚本 / 禁止这一步）。处置：统一为
"脚本可复用；**建页必须一页一次并渲染**；禁止一次生成多页后只看终评"。

## 没发现偏离的部分（避免只报坏消息）

- 原生优先、不做 HTML→截图：全流程没有截图粘贴路径；
- 单一事实源与增量修改：`plan.json` 与 `deck.pptx` 的关系正确，S6.5 回灌有设计；
- 评分器只作诊断：`selfcheck` 不阻断交付（除 `--strict`）；
- 窗口策略、租约单写者、文字饱满度、Origin 出图、装饰白名单：均已落地并有测试。

## 处置顺序

1. 偏离 2、7（文档层面，立刻能改）；
2. 偏离 1（把 COM 能做的 XML 后处理改回 COM）；
3. 偏离 3（模板 16 号对齐）；
4. 偏离 4、5、6（待补 A/B/C，代码量最大）；
5. 偏离 5 未实现期间，文档必须标注。
