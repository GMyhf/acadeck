# 原生修改、插页与并行合并

固定在当前 PowerPoint 工作稿上小改时，用 scripts/native_revision.py。PowerPoint 通过 COM 写入，PPTX 包只用于读回。当前草稿仍是唯一的演示稿。预演文件与检查文件是短命的内部副本，不进入交付，也不替代当前打开的工作稿。

## 看清对象再提交修改

运行以下命令读取原生页 ID、实际张数、对象 ID、名称、当前文本和几何。复制图形名称也能定位。名称重复时改用对象 ID。

~~~powershell
python skills/acadeck/scripts/native_revision.py --deck work/deck.pptx inspect --out work/current.json
~~~

每条修改写入预期的旧值和实际要写的新值。逐页位置用 SlideID 定位，插页后依然有效。请用 inspect 的实际读数替换示例中的值。

~~~json
{
  "schema": "acadeck.patch/1",
  "changes": [
    {"slide": 265, "shape": "实验标题", "field": "text", "before": "结果", "after": "实验结果"},
    {"slide": 265, "shape": 7, "field": "top", "before": 100, "after": 108},
    {"slide": 265, "field": "notes", "before": "", "after": "汇报人甲 · 15 秒\n先讲轨迹。"}
  ],
  "insertions": [
    {"after": 265, "key": "methods-divider", "role": "DIVIDER", "title": "实验方法"},
    {"after": "@methods-divider", "key": "release-method", "role": "CONTENT",
     "group": "release", "title": "释放方法", "body": "到达标记后松手。",
     "notes": "汇报人乙 · 12 秒\n沿线把圆盘送到释放点。"}
  ]
}
~~~

- 普通原生文本用 text，保留改动范围以外的原生格式。位置和尺寸分别用 left、top、width、height，单位为点。对同一形状的不同字段可并行修改。
- 换普通内嵌位图用 picture。before 用 inspect 中的图片 SHA-256，after 用 {"file":"assets/new.png"}。素材路径相对该修改单。PowerPoint 重新嵌入图片并保留名称、帧位置和层级。原图有裁剪、自定义效果、连接线、超链接或动画时，在 PowerPoint 内处理，避免重新嵌入破坏原对象。
- 讲稿直接改 PowerPoint 的备注正文。不要把讲稿 Markdown 当成原稿的输入。原生公式保留在 PowerPoint 内编辑，核验会检查其他对象与公式仍在。

## 人工改稿后的自动对账

用户照常在 PowerPoint 里改稿。Agent 查页时，inspect 会拿磁盘上的当前页与最近的基准比较。apply 写入前会再读取原生 PowerPoint 当前打开的稿件，因此同一个 PowerPoint 实例里的未保存编辑也能看到。page_session 的查页和写入同样使用此流程。报告显示对象名及 ID 和旧值、新值，保留命令的 JSON 标准输出。

每次保存核验通过，稿件旁的 .acadeck 文件夹会保存最近快照和压缩的历史快照。之前在其他页出现、还未随该页操作报告的人工修改会留到后来访问该页。内部页码属于同步产物，章节、正文、备注、版式、对象增删、动画及切换纳入比较。若没有旧快照，首次核验通过的保存建立基线。

预期旧值与人工改动冲突时，先显示报告再停下。保留手工调整，除非用户要求覆盖对应字段。默认流程不需要用户手动运行 snapshot_deck.py 或 diff_deck.py。

## 并行编辑与合并

团队约定一个已提交的基准 PPTX。每个人或 agent 在自己的工作区写修改单与素材。真人也可直接在 PowerPoint 中编辑一份分支文件，再提取可合并的部分。

~~~powershell
python skills/acadeck/scripts/native_revision.py --deck work/base.pptx capture work/physics-branch.pptx --namespace physics --out work/physics.json
python skills/acadeck/scripts/native_revision.py --deck work/deck.pptx merge work/physics.json work/results.json --out work/merged.json
python skills/acadeck/scripts/native_revision.py --deck work/deck.pptx apply work/merged.json --preview work/revision-previews
~~~

- capture 支持已有对象的正文、位置、尺寸、普通图片和讲稿备注，以及新增整页。图片资源随修改单的 assets 目录保存。新增整页保留分支 PPTX 路径，通过 PowerPoint 的 InsertFromFile 原生导入，分支文件须仍然可访问。涉及特殊素材、跨页链接与动画的导入页，需要查看预览和放映。
- merge 可离线运行。不同页、不同对象或不同字段可合并。同一字段改成相同值时去重，改成不同值时列出双方。共同锚点的不同新增页按输入修改单顺序放置。原稿基准值已变又与目标值不同的操作也会报告冲突。
- 已有页的删除、重排、对象增删或跨页 Morph 关系重建，需要在汇总稿中原生处理。修改单在保持原稿身份的前提下合并受支持的内容。原生实时多人共编仍可使用 Microsoft 365 的 PowerPoint 共同创作。Git 用于审查修改单、讲稿、清单和素材，也可用 Git LFS 保存 PPTX 快照。
- 汇总人执行 apply。它先在 PowerPoint 的临时预演中应用修改并核验，一致后回写原稿。原稿在预演期间如果有新修改，会保留当前版本并停止回写。保存后再次读回，检查页序、对象、图片、公式、备注、切换和动画。布局仍需看预览，动画语义仍需靠实际放映核对。

## 逻辑页和讲稿

插页自动重新计算逻辑页码。手动插页或修改备注后，可以单独运行同步。

~~~powershell
python skills/acadeck/scripts/native_revision.py --deck work/deck.pptx sync --numbering shared --outline work/outline.md --script work/speaker-notes.md
~~~

- group 标记连续动画页所属的组。shared 在组内显示同号，first 只在第一张显示。同一组必须连续。旧稿上连续的相同数字页脚可用于首次回认；旧稿只有组首有页脚时，需用 field 为 group 的修改明确绑定各张。原有名称含 pagenum 或 page-number 的页码文本框会沿用其样式。
- CONTENT 计页并显示页脚，COVER 计页且留空页脚，DIVIDER 和 UNNUMBERED 跳过编号，APPENDIX 用「附 n」并从正常放映与讲稿移出。要标记已有页，用 field 为 role 的修改。旧稿可从已有隐藏状态和章标题对象回认部分角色。
- 插页或页组、角色调整后，会从保存后的 PPTX 自动写出提纲和讲稿。默认与 PPTX 同目录生成 *.outline.md 和 *.speaker-notes.md，可用 --outline / --script 指定。备注以“汇报人甲 · 15 秒”开头时，计入时长；0 秒备注留给过场等无需口播的页。提纲同时列实际张数和逻辑页码。
