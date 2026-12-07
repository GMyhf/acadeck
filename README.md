# acadeck

acadeck 是面向学术报告和 CUPT 答辩的 PowerPoint 技能。它用桌面版 PowerPoint 编辑原生 .pptx。你可以直接在 PowerPoint 里改字、挪图或插页，再让 Agent 从当前稿接着做。

| 常见任务 | acadeck 的做法 |
| --- | --- |
| 从提纲开始做一份答辩 PPT | 逐页搭建可编辑的文字、图形和公式，配合讲稿、动画与平滑切换。 |
| 人工改完一页，让 Agent 修改另一处 | 查页和写入前自动报告人工改动，核验通过后留下新的逐页快照。 |
| 多人或多个 Agent 分工改稿 | 按原生页 ID、对象和字段提交修改单。合并不同字段，对冲突列出双方的值。 |
| 插入过场、实验图或动画接续页 | 自动同步逻辑页码、PPT 备注导出的讲稿和提纲。动画组可共用页码。 |

## 安装

~~~powershell
git clone https://github.com/Very12345/acadeck.git
cd acadeck
python -m pip install pywin32 lxml latex2mathml pillow python-pptx
~~~

自动写入需要 **Windows、Python 3.10+ 和桌面版 Microsoft PowerPoint**。原生公式还会用到 Microsoft Word 或 Office 的数学转换组件。开发和回归验证使用 PowerPoint 2021 LTSC x64，版本 16.0.14326.20454。Microsoft 365 和其他版本的显示或播放能力以对应版本为准。比较已保存的修改、合并修改单可以离线运行。 [技术实测](docs/03-native-authoring-routes.md)

Agent 可以直接读取 [SKILL.md](skills/acadeck/SKILL.md)。支持本地技能目录的客户端，也可把整个 skills/acadeck 文件夹复制或链接到自己的技能目录。普通的请求就能说明意图，例如「在这份 PPT 里把第 14 张的主图换成这张，保留标题和动画」。

## 先试一个原生页面

在仓库根目录运行下面两条命令。第一条建一个试用稿，第二条查看保存后的原生页 ID 与对象。实际工作时，把路径换成你当前的 PPT。

~~~powershell
python skills/acadeck/scripts/page_session.py --deck work/example.pptx page --title "实验结果"
python skills/acadeck/scripts/native_revision.py --deck work/example.pptx inspect --out work/current.json
~~~

### 人工改完，Agent 接着改

在 PowerPoint 里直接编辑。Agent 下次查询目标页或准备写入时，会显示你改了哪些字、移动或增删了哪些对象，以及备注和动画的变化。同一个 PowerPoint 实例里尚未保存的编辑，也会在写入前读取。

每次验证保存后，稿件旁的 .acadeck 文件夹会更新当前快照并保留历史快照。还没随目标页报告的改动会留到之后。已有的 PPT 从第一次通过核验的保存开始有自动 diff 基线。

### 并行修改与合并

多人从同一版开始，可以分别提交 JSON 修改单。人工编辑的 PowerPoint 分支可以用 capture 提取受支持的修改和新增整页。合并不同字段时会保留两边的改动。同一字段出现不同目标值时，工具会显示冲突，供汇总者处理。

~~~powershell
$Tool = "skills/acadeck/scripts/native_revision.py"
python $Tool --deck work/base.pptx capture work/theory.pptx --namespace theory --out work/theory.json
python $Tool --deck work/deck.pptx merge work/theory.json work/results.json --out work/merged.json
python $Tool --deck work/deck.pptx apply work/merged.json --preview work/previews
~~~

apply 先用 PowerPoint 预演，再写回当前稿，并从保存后的文件复核页序、对象、公式、媒体、动画和备注。自动合并覆盖普通文本、位置与尺寸、普通内嵌图片、备注和新增整页。已有页的删除与重排、复杂对象和动画配对需要在主稿里处理。Git 可以审查修改单并保存 PPTX 版本，同一份 PPT 的实时多人编辑可用 PowerPoint 共同创作。 [修改单与冲突处理](skills/acadeck/references/35-native-revision.md)

### 实时共编与 Git 工作树

可以在 Microsoft 365 的 PowerPoint 共同创作稿里打开 acadeck 任务窗格，让真人继续编辑，多位 Agent 并行提交对象修改。任务窗格按顺序核对并写入，过期或不一致的操作停下来核查。适合简单文本及位置、尺寸改动。

也可以使用 Git worktree 分开操作本地副本，把修改单提交到 PR。汇总人可同时读取几个提交或 PR 的修改单、检查冲突并通过原生 PowerPoint 写回。现有自动 diff、逻辑页码和讲稿同步继续适用。 [两条协作路径与测试方法](skills/acadeck/references/36-collaboration.md)


### 统一编号与讲稿

插页后自动同步。你在 PowerPoint 里手工调整了页序或备注，也可以让 Agent 单独运行：

~~~powershell
python skills/acadeck/scripts/native_revision.py --deck work/deck.pptx sync --numbering shared --outline work/outline.md --script work/speaker-notes.md
~~~

页码按逻辑页计算，过场可留空。shared 表示同组接续页共用页码，first 表示只在组首显示。讲稿以保存后的 PowerPoint 备注为准，提纲同时列出实际张数和逻辑页码。

## 开发与验证

~~~powershell
python skills/acadeck/scripts/test_diff_deck.py
python skills/acadeck/scripts/test_native_revision.py
~~~

第一项验证离线差异读取，第二项在临时稿里验证原生编辑、并行合并、插页、页码和自动 diff。原生回归需要桌面版 Office。

- [技能入口](skills/acadeck/SKILL.md)
- [原生编辑与回灌](skills/acadeck/references/18-native-roundtrip.md)
- [对象修订与并行合并](skills/acadeck/references/35-native-revision.md)
- [第三方模板署名](skills/acadeck/assets/templates/ATTRIBUTION.md)和[图标许可](skills/acadeck/assets/icons/LICENSE.md)

仓库用于维护技能、脚本和文档。答辩稿、实验素材和运行时快照放在各自项目里。
