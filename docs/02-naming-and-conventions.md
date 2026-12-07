# 命名与目录规范

> 目的：让 20 个 md、15 个脚本在半年后仍然可读、可 diff、可被 agent 可靠引用。
> 违反规范的提交不接受。

## 1. 目录职责（一人一职，禁止混放）

| 目录 | 只放什么 | 禁止放什么 |
|---|---|---|
| `docs/` | 面向**开发者**的分析报告、架构、逆向、决策记录 | skill 运行时给 agent 看的执行手册 |
| `skills/acadeck/references/` | 面向**执行 agent** 的执行手册（被 SKILL.md 引用） | 开发者笔记、临时分析 |
| `skills/acadeck/scripts/` | 可跑通、可复现的脚本 | 一次性试验代码（试验完删除或移入 `docs/`） |
| `skills/acadeck/data/` | 机器可读的静态数据（json） | 运行期产物 |
| `skills/acadeck/assets/` | 模板、图标、字体索引等二进制或索引入口 | 生成出来的图片 |
| `.recon/` | 参考件解包、渲染、实验产物（**不入库**） | 任何要长期保留的东西 |
| `output/` | skill 运行期产出（**不入库**） | 手写代码 |

## 2. 文件命名

### Markdown
- 一律 **kebab-case**：`04-outline-review.md`。
- `references/` 与 `docs/` 下的**序列文件必须带两位数字前缀**，前缀决定阅读顺序，不决定阶段号（一一对应时保持一致）。
- 前缀递增以 10 为间隔，便于插入：`00, 10, 20 …`；若已有 01..07 则继续 `08`，不要重排别人。
- 一文件一主题。超过 ~400 行考虑拆分，并在开头写"本文件负责/不负责"。

### Python
- **snake_case**：`build_vocab.py`、`probe_deck.py`。
- 动词开头表达用途：`build_`（从源生成数据）、`check_`/`verify_`（校验）、`probe_`（探测）、`render_`（渲染）、`sync_`（同步）。
- 测试文件 `test_<module>.py`，放 `scripts/tests/`。
- 每个脚本必须：
  1. 顶部 docstring 写**用途 + 用法 + 依赖**；
  2. `main()` + `if __name__ == "__main__":`；
  3. `--help` 可读；
  4. 幂等（重跑结果一致）；
  5. 退出码：0 成功、1 校验失败、2 用法错误。

### 数据
- **snake_case.json**：`animation_presets.json`、`transitions.json`、`palettes.json`、`reference_tokens.json`。
- 顶层必须是对象 `{}`（便于加 `schema_version`/`generated_from` 元信息），**不要**裸数组。
- 必带：`schema_version`（int）、`generated_by`（脚本名）、`source`（出处）。

### git
- 分支：`main` 直推（单人仓库）。
- commit message：`<scope>: <做了什么>`，正文写**为什么**。scope 取值：`docs` / `skill` / `vocab` / `scripts` / `palette` / `native` / `ref`。
- 一个 commit 一件事。**不要把 68MB 的 pptx 或 `.recon/` 提交进来**（已在 `.gitignore`）。

## 3. 术语表（全库统一，禁止同义混用）

| 术语 | 唯一含义 | 不要混淆 |
|---|---|---|
| **逻辑页** (logical page) | 大纲里的"一页"，占一个**页码** | 不是物理幻灯片 |
| **物理页** (physical slide) | PPT 里真实的一张 slide | 不是逻辑页 |
| **分页** (staging) | 一个逻辑页拆成多张物理页，靠 Morph 连接 | 不是"翻页" |
| **页码** (page number) | 面向观众的编号，只在**逻辑页首张**显示 | 不是 slide index |
| **动效意图** (motion intent) | 在 `plan.json` 里声明的"这页要怎么动" | 不是具体 XML |
| **词表** (vocabulary) | preset/transition/filter 的语义映射数据集 | 不是"模板" |
| **模板** (template) | `.pptx`/`.potx` 壳，含母版与版式 | 不是"设计规范" |
| **设计规范** (design spec) | 本项目视觉宪法 md + `reference_tokens.json` | 不是模板 |
| **原生** (native) | 由 PowerPoint/WPS 自己创建的对象 | 不是"手写 OOXML" |
| **审核** (review) | 子代理按检查清单打回/通过 | 不是"润色" |
| **润色** (polish) | Stage 8 语言与高级色彩处理 | 不是"审核" |

## 4. 引用规范

- md 之间用**相对路径**引用：`[配色](../skills/acadeck/references/02-academic-color-theory.md)`。
- 引用脚本用行内代码 + 相对路径：`` `scripts/verify_vocab.py` ``。
- 引用参考件页码写 `[2] p.17`，不要写 `第17张幻灯片`。
- 引用外部来源必须给完整 URL；无法核实的写"未能核实"，**不许编**。

## 5. SKILL.md 的写法约束

- 入口只做**路由**，不写执行细节（细节在各 `references/`）。
- 每个阶段一行：`Stage N · 名称 → references/NN-xxx.md`。
- 硬规则用 `**硬规则**` 前缀；参考建议用 `**参考**` 前缀（沿用 ppt-master 的约定，便于 agent 区分约束力）。
