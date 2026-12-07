# S3 · 伴读：原生创作·目录先行

> 执行手册是 [`11-native-build-and-toc.md`](11-native-build-and-toc.md)（画布、模板、字体、进程卫生、Morph 接口）。
> 操作动词查 [`20-operations.md`](20-operations.md)。本文只给"下不去手"的那几步。

## 1. 这一步在干什么 / 什么时候翻这份文档

一句话：用 PowerPoint 原生对象立起骨架——画布、母版、目录页、空页外壳，全部增量落进同一个 `work/deck.pptx`。

翻本文的触发条件：

- 驱动连不上，或连上了但保存异常；
- 想写个脚本一次把页面全生成出来；
- 模板的占位符提示文字换不掉；
- 页面越建越慢，桌面上都是闪过的窗口；
- 目录页的章节与 `outline.md` 对不上。

## 2. 卡住了看这里

| 症状 | 动作 |
|---|---|
| `PowerPoint.Application` 起得来，动画或保存却出怪事 | 先验 `Application.Path` 指向真 PowerPoint；WPS 冒充驱动的表现见 11 §3.1b，验不过就报错退出，不要接着建 |
| 想一次生成整份页面 | 停。流程里没有批量构建：只允许 `deck_ops.py add-blank` 建空壳、`clone/move/swap/delete` 调结构，见 [`../SKILL.md`](../SKILL.md) 的"没有批量构建"一节 |
| 模板的"单击此处添加标题"换不掉 | 按占位符类型定位（`ph:title`、`ph:body`、`ph:subtitle`）；按字面匹配会静默换不掉（11 §3.2b） |
| 越建越慢，结束后还留着 `POWERPNT.EXE` | 窗口绑定后只显示一次，不再反复切；`SaveAs` 后 `Close`，结束 `Quit`，用 `try/finally` 兜底（11 §6） |
| 建了三页才发现坐标偏、字体不对 | 每建 1~2 页渲染一次看（`../SKILL.md` 的"建一页，看一眼"）；攒到十几页再返工是重做 |
| 要画的东西目录里没有 | 先 `ops.py --list` 与 `--describe`；确实没有，就补进 `ops.py`、20 号与测试，不要临时手摆 |

## 3. 检查清单

- [ ] `work/deck.pptx` 打得开、无修复提示，画布 16:9
- [ ] `Application.Path` 指向 Microsoft PowerPoint（WPS 冒充时这一条不过）
- [ ] 目录页章节与 `outline.md` 逐字一致，且不显示页码
- [ ] 中西文字体都设了：`<a:ea>` 与 `<a:latin>` 都在
- [ ] 页数 = `outline.md` 逻辑页清单的条数，本步不自增页
- [ ] 每次落盘都写同一个 `deck.pptx`，没有新建第二份
- [ ] `verify_deck.py` 0 阻塞
- [ ] 结束后没有残留的 `POWERPNT.EXE`

## 4. 常见错误

| 错误 | 后果 |
|---|---|
| 照着大纲重新生成整份 deck | 改过的页被覆盖，等于退回重编译 |
| 手写一长串 COM 调用去重复已有操作 | 命名飘、默认值串，下一个 agent 看不见 |
| 模板示例页留着当装饰 | 交付物里出现"单击此处添加标题" |
| 攒够十几页再渲染 | 一个盖住标题的色块，要重做好几页 |
