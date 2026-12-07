# PowerPoint 协作方式

## 实时共编试用

实时路径把 Agent 的普通对象修改交给当前 PowerPoint 里的 Office.js 任务窗格。PowerPoint 继续负责 OneDrive 或 SharePoint 上的多人同步。多个 Agent 可以同时提交任务，每间房间由一个任务窗格排队写入，每次写入前按页 ID、对象 ID 和字段比较旧值。正式共编请用具有 PowerPointApi 1.5 的客户端，例如 Microsoft 365 桌面版或 PowerPoint 网页版。2021 LTSC 不满足这一接口要求，可以继续使用桌面 COM 流程。

### 配置一个测试房间

1. 在能运行受信 HTTPS 的主机生成或准备证书。仅本机试用时，证书要能验证 localhost。团队部署时证书要匹配共享服务的域名。
2. 启动中继。默认只有本机能连接，团队需要跨机器访问时才能指定 --bind 和 --public-url。配置包含口令，放在项目忽略的 .acadeck 目录，重启使用新的文件名。

~~~powershell
python skills/acadeck/scripts/live_powerpoint.py --settings .acadeck/live.json serve --cert local-cert.pem --key local-key.pem
~~~

3. 在许可允许的 Office 客户端中加载 https://localhost:8743/manifest.xml 所提供的加载项清单。用一份 OneDrive 或 SharePoint 上的测试稿打开任务窗格「acadeck 共编」，输入房间名和配置中的 editor_token。任务窗格会把房间绑定到当前稿。真人共编者正常打开同一份稿。只有一个任务窗格承担 Agent 写入，其余真人可以在各自的 PowerPoint 中继续编辑。
4. Agent 配置只需要 url 和 agent_token。用任务窗格读取选中页 ID，随后 inspect 可返回页中对象 ID、可读字段和与最近基线的差异。用户允许实时修改的普通文本框在 PowerPoint 选择窗格中命名为 aca-live:名称，避免 Office.js 未识别的内联公式被当作普通文本替换。

~~~powershell
$Live = "skills/acadeck/scripts/live_powerpoint.py"
python $Live --settings .acadeck/agent.json inspect --room demo --wait 8 256
python $Live --settings .acadeck/agent.json apply --room demo --id agent-a-01 --wait 8 patches/agent-a.json
python $Live --settings .acadeck/agent.json status --room demo --id agent-a-01
~~~

实时修改单复用 native_revision 的 changes 格式，只接收普通文本和位置、尺寸。带备注、插页、公式、模型、媒体及讲稿同步的修订仍走桌面原生工作流。有人改过目标字段时，中继返回冲突和当前值，可由 Agent 基于当前状态重新提交。重复提交同一任务 ID 会读回原任务。任务窗格失联、写后不一致，或目标对象的未指定字段同时变化时，会显示 needs-review，并暂停后续写入，负责该稿的人检查原稿后在窗格确认恢复。

实时中继只有当前会话的对照基线，重启后重新 inspect。长期快照、按页保留人工 diff、备注和提纲导出继续由 native_revision 管理。Office.js 和 PowerPoint 的远程共编没有跨客户端原子比较写入的接口，真人和 Agent 碰巧同时改同一字段时，还要检查 PowerPoint 自己的冲突提示。Agent 禁止自动重放已进入 needs-review 的任务。

### 双端验收

用两个独立的 Microsoft 365 客户端打开同一份测试稿，在其中一台接入任务窗格。两个 Agent 在不同对象上提交修改，确认另一台也看到变动。接下来先 inspect，真人在第二台改同一字段，再让 Agent 带旧值提交，检查冲突结果和原稿。最后断开一个正在处理的任务，确认队列暂停。用桌面流程对测试稿运行 sync，核对备注、讲稿和逻辑页码。

[微软共同创作说明](https://support.microsoft.com/en-us/powerpoint/work-together-on-powerpoint-presentations) · [PowerPoint API 和版本](https://learn.microsoft.com/en-us/javascript/api/requirement-sets/powerpoint/powerpoint-api-requirement-sets) · [Office Add-in 清单](https://learn.microsoft.com/en-us/office/dev/add-ins/develop/add-in-manifests)

## 工作树、修改单与 PR

团队可以把同一份基准保存为本地文件，给每位成员一个 worktree。人可以编辑自己的副本后 capture，Agent 也可以直接写 JSON。工作树在同一仓库的独立分支上。--deck 为可选项，只读复制基准文件到该工作树的 .acadeck/base.pptx 和 editing.pptx，Git 默认忽略这两个文件。向用户交接新 worktree 时，把目录附到当前协作会话。

~~~powershell
python skills/acadeck/scripts/collaboration_git.py start theory --base main --deck work/base.pptx
# 在输出的工作树目录内执行
python skills/acadeck/scripts/native_revision.py --deck .acadeck/base.pptx capture .acadeck/editing.pptx --namespace theory --out patches/theory.json
git add -- patches/theory.json
git commit -m "Revise theory slides"
python skills/acadeck/scripts/collaboration_git.py pr --base main --title "修订理论页" --body-file .acadeck/pr-body.md
~~~

PR 只提交明确愿意共享的修改单和素材。需要共享替换图片或整页供稿时，把经选择的文件放在 patches/assets 下，修改单使用 assets/ 开头的相对路径。capture 自动提取的素材路径可据此整理。供稿 PPTX 若被 Git 默认忽略，只能在确认可共享后对明确文件进行暂存。

从汇总工作树写入前，可以同时审查多个本地分支或远端 PR：

~~~powershell
python skills/acadeck/scripts/collaboration_git.py review --deck work/deck.pptx --base origin/main --ref slides/theory --pr 42 --out .acadeck/merged.json
python skills/acadeck/scripts/native_revision.py --deck work/deck.pptx apply .acadeck/merged.json --preview work/previews
~~~

review 固定待审提交，从 Git 对象读取变化的修改单及明确引用的素材，报告冲突并生成汇总 JSON。它不签出 PR、不执行分支代码、不改 PPT，也不会替你接受或合并 GitHub PR。生成的素材目录必须和汇总 JSON 一起保留直到完成原生应用。应用后仍会检查已有快照、动画、媒体、备注和页码。Git 分支合并管理提案，PPT 对象合并管理演示稿本身。

## 本地验证

~~~powershell
python skills/acadeck/scripts/test_collaboration.py
node --test skills/acadeck/scripts/test_live_transaction.mjs
$env:ACADECK_NATIVE_COLLAB_TEST = '1'
python skills/acadeck/scripts/test_collaboration.py
python skills/acadeck/scripts/test_native_revision.py
~~~

自动测试覆盖两个并行 HTTP 提交、任务窗格失联、人工修改导致旧值冲突、Git 本地分支与 PR 头引用，以及原生测试稿的对象回写。Office.js 作业逻辑用模拟适配器测试。双端 Microsoft 365 联机验收依赖支持版本和共享测试稿。

设计参考 [Office.js 对象模型](https://learn.microsoft.com/en-us/office/dev/add-ins/powerpoint/core-concepts)、[PowerPoint MCP 的加载项桥接](https://github.com/kzarzycki/powerpoint-mcp)、[Narrative 的统一命令入口](https://github.com/petronijus/Narrative/blob/main/docs/mcp.md)与[原生导出核验](https://github.com/sbroenne/mcp-server-powerpoint/blob/main/skills/powerpoint-mcp/references/export-and-verify.md)。这些是设计参考，项目各自的源代码与运行环境独立。
