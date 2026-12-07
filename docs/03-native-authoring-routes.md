# 03 · PPT 动画"原生创建/编辑"路线选型报告（实测版）

> 结论全部来自本机实跑。凡未跑通的，原文记录报错，不做美化。
> 实验日期：2026-11-30 · 主机：Windows x64 · Python 3.13.9 (Anaconda)
> 配套代码：`skills/acadeck/scripts/com_smoke.py`、`skills/acadeck/scripts/ppt_driver.py`
> 复现命令见文末 §10。

---

## 0. TL;DR — 路线排序与最终结论

| 排名 | 路线 | 一句话结论 | 能否加动画 | 能否加 Morph |
|---|---|---|---|---|
| **1** | **COM → 真 PowerPoint**（`POWERPNT.EXE /Automation` + ROT 绑定） | **完全可行，本报告主路线** | **YES** | **YES** |
| **2** | **混合路线**（COM 建骨架 + OOXML 精修） | **实测互不破坏，强烈推荐** | YES | YES |
| 3 | 纯 OOXML（python-pptx + 手写 XML） | 兜底可用，动画/切换全自由，但度量全自己算 | 可以（手写） | 可以（手写） |
| 4 | Office.js / Office Add-in | **不能做动画**（API 面为 0），且本机部署成本高 | **NO** | **NO** |
| ❌ | WPS COM（`KWPP.Application`） | **能用来自动化，但加动画会静默丢弃并导致保存崩溃** | **NO** | **NO** |

**给用户痛点的直接回答**：`python-pptx` 文本框度量不准的问题，根因是它在"猜"OOXML。
本机可以走 **COM 让 PowerPoint 自己画** —— 文本框由 PowerPoint 生成，`<a:bodyPr>`、自动换行、
`panose`/`charset` 全部由 PowerPoint 自己算好，并且**动画与 Morph 都能用同一通道写入**。

**一句话架构建议**：
> 用 COM 建所有"需要 PowerPoint 自己度量"的东西（文本框、占位符、图形、动画、Morph），
> 用 OOXML 后处理做 COM 不方便的精修（渐变、裁剪、extLst 元数据），最后**必须**回读校验。

---

## 1. 环境盘点（含注册表/安装路径证据）

### 1.1 已安装的 Office 家族

| 组件 | 是否存在 | 版本 | 证据 |
|---|---|---|---|
| Microsoft PowerPoint | ✅ | **16.0.14326.20454**，x64 | `C:\Program Files\Microsoft Office\Root\Office16\POWERPNT.EXE` |
| 授权形态 | — | **Office ProPlus 2021 Volume（LTSC 永久授权），不是 M365** | `HKLM\SOFTWARE\Microsoft\Office\ClickToRun\Configuration` `ProductReleaseIds = ProPlus2021Volume,VisioPro2021Retail,VisioPro2021Volume`；`Platform = x64`；`VersionToReport = 16.0.14326.20454` |
| WPS Office（演示） | ✅ | **12.1.0.28488** | `D:\Program Files\Kingsoft\WPS Office\12.1.0.28488\office6\wpp.exe` |
| LibreOffice | ❌ **未安装** | — | `C:\Program Files\LibreOffice` 不存在；`where soffice` 无结果 |
| pywin32 | ✅ 已存在 | 随 Anaconda | `import win32com.client` 成功（**无需 pip install**） |
| python-pptx | ✅ | 1.0.2 | `import pptx` 成功 |
| 管理员权限 | ❌ | — | `IsInRole(Administrator) = False` |

`POWERPNT.EXE` 版本信息（PowerShell `VersionInfo`）：

```
FileVersion    : 16.0.14326.20454
ProductVersion : 16.0.14326.20454
CompanyName    : Microsoft Corporation
FileDescription: Microsoft PowerPoint
```

> ⚠️ `14326` 是 Office 2021 LTSC 的 RTM 构建号。**功能上 Morph 完全可用**（见 §3.5），
> 但**枚举值与网上流传的不同**，这点极其关键，见 §3.4。

### 1.2 关于"是否已登录激活"

本次任务未做产品激活状态探测（不属于阻塞项，且 `HKCU\...\Office\16.0\Common\Identity` 之类
需要交互式账号状态才能判定）。**但从实测结果反推：PowerPoint 可以无提示启动、保存 .pptx，
没有出现任何"未激活/只读/受限"提示**，因此对本任务而言授权状态不构成障碍。
如需精确激活状态，应在 GUI 中查看 `文件 → 账户`。

### 1.3 🔴 头号发现：WPS **劫持了 `PowerPoint.Application` ProgID**

这是本次调查最重要的环境结论，直接决定代码怎么写。

```
HKCR\PowerPoint.Application\CurVer
    (默认)   REG_SZ    PowerPoint.Application.14
    .ksobak  REG_SZ    PowerPoint.Application.16      <-- 被 WPS 备份掉的原值

HKCR\CLSID\{91493441-5A91-11CF-8700-00AA0060263B}\LocalServer32
    (默认)   REG_SZ    D:\Program Files\Kingsoft\WPS Office\12.1.0.28488\office6\wpp.exe /Automation
    .ksobak  REG_SZ    C:\Program Files\Microsoft Office\Root\Office16\POWERPNT.EXE /AUTOMATION
```

WPS 把 PowerPoint 的 CLSID 指向了自己的 `wpp.exe`，并把原值改名存进 `.ksobak`（Kingsoft 备份）。

**实测后果** —— 三个 ProgID **全部**落到 WPS：

```python
Dispatch('PowerPoint.Application')     -> Name='Microsoft PowerPoint' Version='14.0'
                                          Path='D:\Program Files\Kingsoft\WPS Office\12.1.0.28488\office6'
                                          Build='12.1.0.28488'          # <-- 这是 WPS！
Dispatch('PowerPoint.Application.16')  -> 同上（同一 CLSID，无法绕过）
Dispatch('KWPP.Application')           -> 同上
```

WPS 还**冒充身份**：`Name` 报 `"Microsoft PowerPoint"`、`Version` 报 `"14.0"`。
**只检查 `Name` 或 `Version` 会完全被骗过去；必须检查 `Path` / `Build`。**

### 1.4 突破方法：绕过 ProgID，直接绑定 ROT

唯一实测可行、**不需要管理员权限**的入口：

```python
win32process.CreateProcess(POWERPNT_EXE, '"...POWERPNT.EXE" /Automation', ...)
# 等它注册进 Running Object Table，然后：
unk = pythoncom.GetActiveObject("PowerPoint.Application")
app = win32com.client.dynamic.Dispatch(unk.QueryInterface(pythoncom.IID_IDispatch))
# 校验：app.Path == r"C:\Program Files\Microsoft Office\Root\Office16"
```

实测输出（`probe2.py`）：

```
launched POWERPNT pid 71392
[1s] GetActiveObject OK
   Name = 'Microsoft PowerPoint'
   Version = '16.0'
   Path = 'C:\Program Files\Microsoft Office\Root\Office16'    # <-- 真身
   Build = '14326'
```

> 备选（本报告未采用）：在 `HKCU\Software\Classes\CLSID\{91493441-...}\LocalServer32`
> 写入用户级覆盖并指向 `POWERPNT.EXE`。HKCU 优先级高于 HKLM，无需管理员，
> 且可随时删除还原。但它会**改变整机 COM 行为**，属于有副作用的机器改动，故未采用。
> 当前实现（拉起 EXE + ROT）零注册表改动、可逆、已封装进 `ppt_driver.py`。

---

## 2. 能力矩阵总表

图例：✅ 实测通过 · ⚠️ 部分/有条件 · ❌ 实测失败 · — 不适用

| 能力 | COM→真 PowerPoint | WPS COM | Office.js Add-in | 纯 OOXML | 混合(COM+OOXML) |
|---|---|---|---|---|---|
| 新建演示 / 16:9 页面 | ✅ | ✅ | ✅ | ✅ | ✅ |
| **原生文本框**（度量不靠猜） | ✅ **PowerPoint 自算** | ✅ | ✅ | ❌ 需自己算 | ✅ |
| 中西文字体分别设置 | ✅ `<a:ea>`+`<a:latin>` | ✅ | ⚠️ 部分 | ⚠️ 手写 | ✅ |
| 形状 / 图片 / 媒体 | ✅ | ✅ | ✅ | ⚠️ | ✅ |
| **加动画**（`<p:timing>`） | ✅ **3/3 效果+3/3 触发** | ❌ **静默丢弃** | ❌ **API 不存在** | ⚠️ 可手写 | ✅ |
| **Morph 切换**（`p159:morph`） | ✅ **3954 实测可写** | ❌ 写不进文件 | ❌ **API 不存在** | ⚠️ 可手写 | ✅ |
| 普通切换效果 | ✅ | ⚠️ 读回假值 | ❌ | ⚠️ | ✅ |
| 旁白/音频嵌入 | ✅ `AddMediaObject2` | 未测（会崩） | ❌ | ⚠️ | ✅ |
| 渐变 | ⚠️ COM 可设基础渐变 | ⚠️ | ⚠️ | ✅ **最灵活** | ✅ **推荐** |
| 图片裁剪 | ⚠️ | ⚠️ | ❌ | ✅ `a:srcRect` | ✅ **推荐** |
| 自定义 `extLst` 元数据 | ❌ | ❌ | ❌ | ✅ | ✅ **唯一入口** |
| 读回校验 | ✅ | ⚠️ 会撒谎 | ⚠️ | ✅ | ✅ |
| 速度（10 页：文本框+动画+Morph） | **0.79s**（核心） | — | — | ~0.03s | ~1s |
| 冷启动成本 | ~1.5–2.4s | ~2s | 需 manifest+HTTPS+sideload | 0 | ~2.4s |
| 退出成本 | Quit 返回 0.00s，进程 ~25s 才真正退出（已优化为 8s 宽限后强杀） | 崩溃 | — | — | 同 COM |
| 稳定性 | ✅ 全程无崩溃 | ❌ **保存必崩** | — | ✅ | ✅ |
| 外部依赖 | 装 PowerPoint | 装 WPS | Office + 浏览器 + 证书 | 无 | 装 PowerPoint |

---

## 3. 路线 A：COM → 真 PowerPoint（**主路线，全绿**）

### 3.1 启动与可见性

| 项目 | 结果 |
|---|---|
| `Application.Visible = True` | ✅ 接受，读回 `-1` |
| `Application.DisplayAlerts = 1`（ppAlertsNone） | ✅ 接受 |
| 必须设 `Visible` 吗？ | 本机**不设也能跑**（`/Automation` 会初始化窗口站）。但设了更稳，成本为零，故保留 |

### 3.2 页面设置 16:9

```
page setup before: 960.0 x 540.0 pt      # 该构建版本新建即为 16:9
page setup after : 960.0 x 540.0 pt      # SlideWidth=13.333*72, SlideHeight=7.5*72
SlideSize enum = 7                        # ppSlideSizeOnScreen16x9
```

python-pptx 回读：`12192000 x 6858000 EMU = 13.333in x 7.500in` ✅

### 3.3 原生文本框 + 中西文混排 + 公式字符

写入文本（含中文/英文/公式符号）：

```
原生动画测试 Native Morph Routing
能量守恒: E = mc^2,  ∫f(x)dx ≈ Σ f(xᵢ)Δx
```

XML 中逐字符验证（`unicode_escape` 输出，排除终端编码干扰）：

```
\u539f\u751f\u52a8\u753b\u6d4b\u8bd5          = 原生动画测试
\u80fd\u91cf\u5b88\u6052                        = 能量守恒
\u222b = ∫   \u03a3 = Σ   \u1d62 = ᵢ           # 公式符号完整保留
```

**字体**（实测最关键的一处"原生优势"）：

```xml
<a:latin typeface="Arial"      panose="020B0604020202020204" pitchFamily="34" charset="0"/>
<a:ea    typeface="微软雅黑"   panose="020B0503020204020204" pitchFamily="34" charset="-122"/>
```

> **`panose` 与 `charset="-122"`(GB2312) 是 PowerPoint 自己填的。**
> 这证明 PowerPoint 真的在本机解析到了这个字体。手写 OOXML 拿不到这层信息 ——
> 这正是"字体替换全靠自己算"痛点的根源。

**自动换行 / 自适应**（python-pptx 必须猜的元数据）：

```xml
<a:bodyPr vert="horz" wrap="square" rtlCol="0"> ... <a:spAutoFit/>
```

代码层面：`TextFrame.WordWrap = -1`、`TextFrame.AutoSize = 1`，
且**现代 `TextFrame2` 对象也可用**（`TextFrame2.WordWrap = -1`，`AutoSize = 1`）。

**中文字体可用性提醒**：本机装了 `微软雅黑 (Microsoft YaHei)`、`Microsoft YaHei UI`、
`Source Han Sans JP`，但**没有 `思源黑体` / `Source Han Sans SC`**。
用"思源黑体"会静默回退。已装字体清单来自
`System.Drawing.Text.InstalledFontCollection`。

### 3.4 ⭐ Morph 枚举值：**3954，不是 3774**

任务描述里给的 `ppEffectMorphByObject = 3774` **在本机被拒绝**。实测：

```
EntryEffect=3774 : FAILED
  com_error (-2147352567, '发生意外。',
    (0, 'Microsoft PowerPoint',
       'SlideShowTransition.EntryEffect : Invalid enumeration value.',
       '', 0, -2147024809), None)
  # HRESULT=0x80020009 DISP_E_EXCEPTION, scode=0x80070057 E_INVALIDARG
EntryEffect=3775 : FAILED  (同上)
EntryEffect=3776 : FAILED  (同上)
```

**正确值来自本机类型库**（`gencache.EnsureModule('{91493440-5A91-11CF-8700-00AA0060263B}', 0, 2, 0)`
生成的模块中 `# from enum PpEntryEffect`）：

```
ppEffectMorphByObject = 3954
ppEffectMorphByWord   = 3955
ppEffectMorphByChar   = 3956
```

实测写回：

```
*** EntryEffect=3954 ACCEPTED readback=3954
*** EntryEffect=3955 ACCEPTED readback=3955
*** EntryEffect=3956 ACCEPTED readback=3956
```

生成的 XML（**真·原生 Morph**）：

```xml
<p:transition spd="slow"
  xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main"
  p14:dur="2000"><p159:morph option="byObject"/></p:transition>
```

> Morph **按形状名字匹配**。跨页做 Morph 必须让同一形状在两页上 `Name` 相同 ——
> 已在 `ppt_driver.py` 的 `add_textbox` 使用示例中体现（`twin.Name = box.Name`）。

### 3.5 动画：`AddEffect` 3/3 效果 + 3/3 触发全部通过

```
ok  MainSequence starts empty -- Count=0
ok  AddEffect Appear/on-click       -- EffectType=1  TriggerType=1 Duration=0.5
ok  AddEffect Fly/with-previous     -- EffectType=2  TriggerType=2 Duration=0.75
ok  AddEffect Fade/after-previous   -- EffectType=10 TriggerType=3 Duration=1.25
ok  MainSequence holds 3 effects -- Count=3
```

产物 XML 中触发类型被正确翻译成语义节点（**不是**只存了个数字）：

```
nodeType 节点: ['clickEffect', 'withEffect', 'afterEffect']    # 三个都在
presetID: ['1', '2', '10']                                     # Appear / Fly / Fade
<p:timing> = True, <p:tnLst> = True, mainSeq = True
```

### 3.6 旁白 / 音频（可选，已实测）

```
generated _smoke_tone.wav (26504 bytes)
AddMediaObject2 ok -> shape '_smoke_tone' type=16        # 16 = msoMedia
media play effect added: EffectType=83                   # msoAnimEffectMediaPlay
```

证据留存：`.recon/comtest-audio.pptx` + `.recon/comtest-verify-audio.txt`。
（规范产物 `comtest.pptx` 用无音频版本，避免模板里带测试音。）

### 3.7 产物验证（不信任 COM 返回值，全部离线复核）

```
zip entries = 39; slide parts = ['ppt/slides/slide1.xml', 'ppt/slides/slide2.xml']
[slide1.xml]
    ok  native <p:sp> shape
    ok  text box marker txBox="1"
    ok  <a:bodyPr> wrap/autofit block
    ok  wrap attribute present
    ok  East-Asian typeface tag <a:ea>
    ok  latin typeface tag <a:latin>
    ok  <a:solidFill> colour
    ok  <p:timing> animation tree
    ok  3 animation <p:par> effect blocks
    ok  <p:transition>
    ok  p159:morph
    ok  p159:morph option="byObject"
python-pptx read-back:
    ok  opened: 2 slides, size 12192000 x 6858000 EMU (13.333in x 7.500in)
    ok  slide1 shapes: 2
        - name='文本框 1' type=TEXT_BOX (17) text='原生动画测试 Native Morph Routing\n能量守恒: '
        - name='文本框 2' type=TEXT_BOX (17) text='Animations: Appear / Fly / Fade'
RESULT: ALL CHECKS PASSED
```

> 注意 python-pptx 回读时形状名是 `文本框 1`（PowerPoint 按界面语言命名），
> 而 `AddEffect` 刚创建时 COM 返回的是英文 `TextBox 1`。**不要用形状名做跨步骤主键**，
> 请用 `Shape.Id` 或自己显式 `Shape.Name = ...`。

### 3.8 性能实测（10 页，每页：文本框 + Fade 动画 + Morph）

```
process launch+bind :   2.36s     (固定成本)
new presentation    :   0.17s
author 10 slides    :   0.57s     (57 ms/页)
SaveAs (PowerPoint) :   0.05s     (PowerPoint 自己写盘，极快)
Quit+reap           :  40.43s  -> 优化后 ~8s
---> authoring core :   0.79s
---> end-to-end     :  43.59s  -> 优化后 ~11s
```

对照 python-pptx 生成同样 10 页（无动画，纯 XML 写盘）：**0.03s**。

> 差距来自进程启动，不是单页成本。**务实结论**：
> 一页 60ms 级别的 COM 开销，对"生成一份几十页的课件"完全可接受；
> 但**不要把 COM 放进"每页保存一次"的循环**，应当一次会话批量做完再存。

### 3.9 ⚠️ Quit 是异步的 —— 会引发"上一次的僵尸进程卡死下一次"

实测（仪器化计时）：

```
[  3.01s] raw app.Quit() returned in 0.00s      # Quit() 立刻返回
[  3.01s] pids right after Quit: [12036]        # 进程还在
[ 28.70s] STILL ALIVE after 20s: [12036]        # 25s+ 才真正卸载
```

**连带故障**：僵尸 `POWERPNT.EXE` 会让新实例无法注册进 ROT（PowerPoint 是**单实例**应用），
绑定报：

```
TimeoutError: PowerPoint did not appear in the Running Object Table within 60.0s
  (last bind error: com_error | HRESULT=0x800401E3 (-2147221021) | msg=操作无法使用)
  # 0x800401E3 = MK_E_UNAVAILABLE
```

**已在两个脚本中处理**：
1. 启动前预检 → 有存活实例先尝试复用；不可复用且未加 `--reclaim` 时**快速失败**（5.5s 报错），
   而不是干等 60s；
2. `Quit()` 后不傻等 25s，**8s 宽限 + `taskkill /F`**（此时 Quit 已执行，文档早已丢弃，无数据风险）；
3. 默认**不杀**可能属于用户的 PowerPoint，必须显式 `--reclaim`。

实测效果：`--reclaim` 全流程 **21s**（原 45s+），且 `no orphan POWERPNT.EXE`。

---

## 4. 路线 B：WPS COM（`KWPP.Application`）—— **加动画：NO**

WPS Office 12.1.0.28488 实测。`DispatchEx("KWPP.Application")` 可启动、可建演示、可建文本框、
可设 `Font.NameFarEast`，但**动画通道是假的**。

### 4.1 能做的

```
DispatchEx OK
  Name='Microsoft PowerPoint'  Version='14.0'  Build='12.1.0.28488'   # 冒充
 Visible -> -1
slide size: 959.95 x 540.0
 NameFarEast OK -> 微软雅黑
 textbox ok
SaveAs (纯文本框，无动画) -> OK, 62395 bytes, 112 entries, 合法 zip
```

### 4.2 ❌ 不能做的：`AddEffect` 静默丢弃

```
 MainSequence.Count (before): 0
  AddEffect(1)  OK EffectType=1  Index=1
    Timing Dur=0.75 Trig=3
  AddEffect(2)  OK EffectType=2  Index=1
  AddEffect(10) OK EffectType=10 Index=1
 MainSequence.Count (after): 0        # <-- 全部没有注册进去
```

**最危险的地方**：`AddEffect` **不报错**、还返回一个 `EffectType` 正确的对象、
`Index` 永远是 `1`、`Timing.Duration`/`TriggerType` 读写都"成功"。
**只看返回值会以为成功了。**

### 4.3 ❌ 加过动画后保存 → **WPS 崩溃**

在"文本框 + `AddEffect`"之后调 `SaveAs`：

```
AddEffect returned EffectType: 10 | seq.Count = 0
calling SaveAs...
FAILED at saveas : com_error (-2147023170, '远程过程调用失败。', None, None)
quit err:        com_error (-2147023174, 'RPC 服务器不可用。', None, None)
ARTIFACT INVALID: BadZipFile File is not a zip file   size 17358
```

- `0x800706BE (-2147023170)` = **RPC_S_CALL_FAILED** → 服务端进程死了
- `0x800706BA (-2147023174)` = **RPC_S_SERVER_UNAVAILABLE** → 之后连不上
- 落盘文件 17358 字节，有 `PK` 头但**无中央目录**，`zipfile` 判定不是 zip

**固定复现**：两次独立运行都是同样的 17358 字节，非偶发。

另一个症状：一次 `AddEffect` 卡死后，下一次调用直接吃
`0x8001010A (-2147417846) RPC_E_SERVERCALL_RETRYLATER`（"消息筛选器显示应用程序正在使用中"）。

### 4.4 其他 WPS 差异

| 项目 | WPS 行为 |
|---|---|
| `Application.Visible = False` | ❌ 拒绝：`DISP_E_EXCEPTION` / `E_FAIL`。**必须 `Visible = True`** |
| `SlideShowTransition.EntryEffect = 3954` | ⚠️ 接受且读回 `3954`，但**保存的文件里没有 `<p:transition>`** —— 纯属"记账" |
| 崩溃影响面 | 用户自己的 `wpp.exe`(PID 2980) **未受影响**；崩的是 `DispatchEx` 拉起的独立实例 ✅ |

### 4.5 WPS 结论

> **WPS 只能用来做"无动画"的形状/文本自动化。**
> 一旦调用 `AddEffect`，文档就进入一种"计数为 0 但内部状态已污染"的状态，
> 随后**保存必然崩溃并留下损坏文件**。
> `WpsDriver` 因此在 `ppt_driver.py` 中**显式 `NotImplementedError`**，
> 并在异常信息里写明上述所有 HRESULT —— 不允许下游 agent 误用。

---

## 5. 路线 C：Office Add-in / Office.js —— **明确不能做动画**

### 5.1 实测方法与依据

对 **Office.js 官方类型定义**（`@types/office-js`，8.79 MB，2026-11-30 拉取）做
**PowerPoint 命名空间精确切片**（花括号配平），再统计关键词：

```
PowerPoint namespace: <brace-matched slice>

=== precise term scan (isomorph* excluded) ===
  Animation   raw=0    real=0
  Transition  raw=0    real=0
  Morph       raw=0    real=0
  Effect      raw=0    real=0
  Timing      raw=0    real=0
  Trigger     raw=0    real=0
  Audio       raw=0    real=0
  Narration   raw=0    real=0
  Media       raw=22   real=22   # 全部是"媒体占位符类型"枚举，非播放控制
```

（初版 grep 曾命中 30 处含 "morph" 的行，逐条核对后全部是 **"iso*morph*ically"** ——
说明这类关键词检索必须复核，否则会误判。）

PowerPoint 命名空间实际暴露的类型：`Slide`、`SlideCollection`、`SlideLayout`、
`SlideMaster`、`Shape`、`ShapeGroup`、`ShapeLineFormat`、`TextFrame`、`PageSetup`、
`Tag`、`CustomProperty`、`SlideBackground*` 等 —— **覆盖面停在 shapes / slides / text / 背景**。

可用 requirement set：`PowerPointApi 1.0 – 1.10`。**1.10 里也没有动画或切换。**

### 5.2 本机部署成本（注册表实测）

```
HKCU\Software\Microsoft\Office\16.0\WEF\TrustedCatalogs     -> 键不存在
HKCU\Software\Microsoft\Office\16.0\PowerPoint\Security\Trusted Locations
    Location0  %APPDATA%\Microsoft\Templates
    Location1  C:\Program Files\Microsoft Office\root\Templates\
    Location2  %APPDATA%\Microsoft\Addins
```

**没有任何 add-in 受信任目录**，即需要从零配置 sideload。完整成本：

1. 写 `manifest.xml`（GUID、权限、图标、`AppDomains`、SourceLocation）
2. 起一个 **HTTPS** 服务（或 `localhost`/`file://` 受限路径）挂载 `office.js` + 页面
3. 建受信任目录（网络共享或本地目录）+ 注册表项，或在 PowerPoint 里手动 sideload
4. 调试需要 Microsoft 365 的 **Office Add-in 调试工具链**（本机是 2021 LTSC，部分工具不适用）

### 5.3 结论（不含糊）

> **Office.js 不能创建动画，不能创建切换，不能创建 Morph。** API 面为 **0**。
> 即便把部署链路全部打通，**它对本任务的核心需求贡献为 0**。
>
> **判定：不做。** 唯一可能的用途是"让用户在 PowerPoint 里点一下按钮触发我们的服务"，
> 而这用 COM 或纯脚本即可覆盖，不值得引入 manifest + HTTPS + sideload 的部署面。
>
> 诚实说明：本节点是**基于官方 API 契约的分析**，没有真去 sideload 一个 add-in 跑一遍 ——
> 因为 API 面为 0 意味着跑通也证明不了"能加动画"。部署成本已在 §5.2 用注册表实测给出。

---

## 6. 路线 D：纯 OOXML（兜底）

### 6.1 能做什么（自由度最高）

- **`<p:timing>` 完全自由**：任意时序树、任意 `presetClass`/`presetID`、
  任意 `nodeType`（`clickEffect`/`withEffect`/`afterEffect`）、任意 `dur`、延迟、重复
- **`<p:transition>` 完全自由**：包括 `<p159:morph option="byObject|byWord|byChar"/>`、
  `p14:dur`、`spd`
- **`<p:extLst>`**：唯一的自定义元数据入口（COM 不接受）
- 渐变、裁剪、阴影、3D、反射、艺术效果 —— 想写多细写多细

### 6.2 代价（就是用户的原始痛点）

| 代价 | 说明 |
|---|---|
| **文本框度量** | `a:off`/`a:ext`/`a:bodyPr` 全自己算。中文字体度量与拉丁完全不同，算错就溢出/留白 |
| **`panose`/`charset` 缺失** | 手写 `<a:ea typeface="微软雅黑"/>` **拿不到** `panose="020B0503020204020204" charset="-122"`，渲染/替换行为与 PowerPoint 生成的不一致 |
| **占位符继承** | `p:sp` 在 layout/master 上的继承链要自己解析，`idx` 对不上就串版 |
| **自动换行/自适应** | `<a:spAutoFit/>` / `normAutofit` 的 `fontScale`、`lnSpcReduction` 要自己算 |
| **无校验** | 写错了 PowerPoint 可能**静默修复或静默丢弃**（见 §8.1），没有报错 |
| **`cTn` id 唯一性** | timing 树内 id 必须唯一且自洽，否则动画整体失效 |

### 6.3 定位

> **纯 OOXML 是"精修层"和"兜底层"，不是"建骨架层"。**
> 用它建骨架 = 重新踩一遍用户已经踩过的坑。

---

## 7. ⭐ 路线 E：混合路线（**重点评估，实测通过**）

### 7.1 实验设计

```
A  COM 建骨架（文本框 + 图片 + 圆角矩形 + 3 个动画 + Morph）   -> hybrid_a.pptx
B  zipfile 后处理注入精修：
     渐变 <a:gradFill>（替换 solidFill）
     裁剪 <a:srcRect>
     自定义 <p:ext uri="{6C9E5D2A-...}"><acadeck:meta .../></p:ext>
                                                              -> hybrid_b.pptx
C  PowerPoint 打开 B 并另存                                     -> hybrid_c.pptx
D  逐项比对 A / B / C
```

### 7.2 结果：**全部存活**

```
  property       A (COM)      B (+OOXML)   C (re-saved)
  ------------------------------------------------------------
  gradFill       False        True         True
  grad_hex       False        True         True
  srcRect        False        True         True
  extLst         True         True         True
  custom_uri     False        True         True          <-- 自定义 URI 存活
  acadeck_meta   False        True         True          <-- 自定义负载元素存活
  timing         True         True         True
  morph          True         True         True
  n_par          8            8            8
  ea_font        ['微软雅黑']  ['微软雅黑']  ['微软雅黑']
  parts          38           38           38

  A cNvPr ids: ['1', '2', '4', '5']
  C cNvPr ids: ['1', '2', '4', '5']        <-- 形状 id 未被重排
  A cTn   ids: ['1'..'15']  (15 total)
  C cTn   ids: ['1'..'15']  (15 total)     <-- timing id 未被重排

  VERDICT:
    [SURVIVED] gradient fill survived the PowerPoint round-trip
    [SURVIVED] image crop (a:srcRect) survived
    [SURVIVED] custom <p:extLst> survived
    [SURVIVED] custom ext URI survived
    [SURVIVED] custom payload element survived
    [SURVIVED] <p:timing> survived
    [SURVIVED] Morph survived
    [SURVIVED] shape ids stable A->C
    [SURVIVED] cTn ids stable A->C

  RESULT: hybrid route OK
```

PowerPoint 打开 B 时**无任何修复提示**，并正确认出全部对象与动画：

```
opening hybrid_b.pptx ...
OPENED without repair prompt. slides=1
shapes seen by PowerPoint: 3
  [1] 'TextBox 1' id=2 type=17
  [2] 'Picture 3' id=4 type=13
  [3] 'Rounded Rectangle 4' id=5 type=1
MainSequence count after reopen: 3
morph after reopen: 3954
```

### 7.3 结论

> **COM 保存后不会重排 `p:cNvPr` / `p:cTn` id，也不会丢掉手写的 `extLst`。**
> 混合路线安全，两者**互不破坏**。

### 7.4 ⚠️ 但是：**放错位置的 OOXML 会被静默丢弃**

第一轮实验我犯了个错，结果非常有教育意义：把 `<a:srcRect>` 塞进了 `<a:blip>` **内部**
（正确位置是 `<p:blipFill>` 下、`<a:blip>` 的**兄弟节点**）。

```
[gradient] solidFill occurrences before=2, replaced=1
[crop] srcRect injected into <a:blip>: 1 replacement
...
  srcRect        False        True         False      <-- B 有，C 没了
```

- B 文件里**确实有** `<a:srcRect>`，语法也合法
- PowerPoint **打开 B 时没有任何报错、没有修复提示**
- 但它**不把那个位置当裁剪**，重存时**静默丢弃**

**教训**：
> 仅凭"PowerPoint 能打开、没报错"**不能**证明 OOXML 写对了。
> **必须走一遍 打开 → 另存 → 逐项 diff 的往返验证。**

同一轮还发现：**PowerPoint 自己已经写了 `<p:extLst>`**（内含 `p14:creationId`），
所以自定义 `<p:ext>` 必须**追加进已有的列表内部**，不能再建第二个 `<p:extLst>`（违反 schema）。

修正后全部通过（§7.2）。这两个坑已写成 `ppt_driver.py` 里
`inject_src_rect_crop()` / `inject_custom_ext()` 的 docstring 与注释。

### 7.5 建议的混合分工

| 阶段 | 工具 | 内容 |
|---|---|---|
| 骨架 | **COM** | 新建、页面、文本框、占位符、图形、图片、表格、动画、Morph、媒体 |
| 精修 | **OOXML** | 渐变/图案填充、`a:srcRect` 裁剪、`p:extLst` 元数据、特殊 timing 微调 |
| 收尾 | **COM（可选）** | 打开并另存一次，让 PowerPoint 规范化为它自己的格式 |
| 校验 | **离线** | unzip → 断言关键标签；python-pptx 回读；**往返 diff** |

---

## 8. 踩坑清单（全部为实测，非推测）

### 8.1 PowerPoint / COM 侧

| # | 坑 | 现象 | 处理 |
|---|---|---|---|
| 1 | **WPS 劫持 ProgID** | `Dispatch('PowerPoint.Application')` 静默给到 WPS，且冒充 `Name`/`Version` | 拉 `POWERPNT.EXE /Automation` + ROT；**校验 `Path`** |
| 2 | **Morph 枚举值错误** | 3774/3775/3776 → `E_INVALIDARG` "Invalid enumeration value" | 用 **3954/3955/3956** |
| 3 | **WPS 污染共享类型库** | `gen_py` 缓存了 WPS 生成的早绑定模块；早绑定调 `Presentation.Slides` 报 `0x800706B5 RPC_S_UNKNOWN_IF`（"接口未知"） | **一律晚绑定**（`win32com.client.dynamic`）+ **全位置参数**；提供 `purge_poisoned_typelib_cache()` |
| 4 | **Quit 异步** | `Quit()` 0.00s 返回，进程 25s 后才退 | 8s 宽限 + 强杀 |
| 5 | **单实例 + 僵尸进程** | 残留 `POWERPNT.EXE` → 新实例绑不上，`0x800401E3 MK_E_UNAVAILABLE`，干等 60s | 启动前预检；默认快速失败 + 明确指引，`--reclaim` 才杀 |
| 6 | **形状名会变** | COM 建完叫 `TextBox 1`，回读变 `文本框 1`（界面语言） | 用 `Shape.Id` 或显式命名做跨步主键 |
| 7 | **`AdvanceOnTime` 陷阱** | 设 `True` 会写 `advTm="0"`，导致该页**自动立刻翻页** | 不碰它；只设 `Duration` |
| 8 | **`Visible` 语义相反** | PowerPoint 接受 `Visible=True`；WPS **拒绝** `Visible=False` | 一律 `Visible=True` |

### 8.2 OOXML 侧

| # | 坑 | 现象 | 处理 |
|---|---|---|---|
| 9 | **`a:srcRect` 位置** | 放进 `<a:blip>` 内 → 能打开、无报错、**重存时静默丢弃** | 放在 `<p:blipFill>` 下作 `<a:blip>` 的**兄弟** |
| 10 | **`p:extLst` 只能有一个** | PowerPoint 已写自己的 `extLst` | 自定义 `p:ext` **追加进已有列表内部** |
| 11 | **"能打开"≠"写对了"** | 非法位置/未知元素**无任何提示** | 必须做**打开→另存→diff** 往返验证 |
| 12 | **就地改写 zip 会截断** | `_rewrite_slide(B, B)` → `BadZipFile: Truncated file header` | 写临时文件再 `os.replace`（已修） |

### 8.3 环境/工具侧

| # | 坑 | 现象 | 处理 |
|---|---|---|---|
| 13 | **中文终端乱码** | cp936 控制台把正确的中文显示成 `΢���ź�`，**看着像数据错了，其实没错** | 用 `unicode_escape` / 二进制核对真相；脚本内 `sys.stdout.reconfigure(encoding='utf-8')` |
| 14 | **`grep morph` 误报** | 命中 30 行，全是 "iso**morph**ically" | 关键词检索后逐条复核 |

---

## 9. 推荐主路线与降级链

```
                   ┌─────────────────────────────────────────────┐
  主路线 (本机可用) │ COM → 真 PowerPoint  (POWERPNT.EXE /Automation)│
                   │  + OOXML 后处理精修 + 离线往返校验             │
                   └─────────────────────────────────────────────┘
                                      │ 失败/不可用
                                      ▼
   降级 1           纯 OOXML（python-pptx 建骨架 + 手写 timing/transition）
                    · 动画/Morph 仍可做，代价是度量自己算
                    · 无外部依赖，任何机器都能跑
                                      │ 需要 PowerPoint 渲染/导出
                                      ▼
   降级 2           LibreOffice UNO（本机未安装，未实测）
                    · ⚠️ 注意：LibreOffice **不支持** Morph 与 pptx 动画编辑，
                      只适合渲染/转 PDF/转图片
                                      │
                                      ▼
   ❌ 不推荐        WPS COM —— 加动画会静默丢弃并崩保存（§4）
                    WPS 仅可用于"无动画"的形状/文本自动化
```

**决策规则（给后续 agent）**：

```
if 需要 动画 或 Morph:
    if 真 PowerPoint 可用:  → COM + OOXML 混合       # 首选
    else:                   → 纯 OOXML（手写 timing） # 不要用 WPS
elif 只需要 静态排版:
    python-pptx 足够；只有"文本框度量不准"时才升级到 COM
```

---

## 10. 复现方式与产物清单

### 10.1 运行

```bash
cd D:\Work\CUPT

# 主 smoke test（幂等；失败时打印精确 HRESULT 与 COM 错误文本）
python skills\acadeck\scripts\com_smoke.py --keep

# 含音频嵌入测试
python skills\acadeck\scripts\com_smoke.py --with-audio --keep

# 环境脏了（有僵尸 POWERPNT.EXE）时
python skills\acadeck\scripts\com_smoke.py --reclaim

# 驱动库自检
python skills\acadeck\scripts\ppt_driver.py
```

退出码：`0` 全通过 · `1` 断言失败 · `2` 环境问题（PowerPoint 缺失） · `3` 看门狗超时。

### 10.2 产物

| 路径 | 内容 |
|---|---|
| `.recon/comtest.pptx` | **规范产物**：2 页、16:9、原生文本框（中英+公式）、3 个动画（3 种触发）、两页 Morph |
| `.recon/comtest-verify.txt` | 上述产物的完整验证日志（UTF-8） |
| `.recon/comtest-audio.pptx` / `comtest-verify-audio.txt` | 音频嵌入测试的证据 |
| `.recon/hybrid-verify.txt` | 混合路线 A/B/C 三轮比对日志 |
| `.recon/hybrid_a|b|c.pptx` | 混合路线三个阶段的产物 |
| `skills/acadeck/scripts/com_smoke.py` | 可重复 smoke test |
| `skills/acadeck/scripts/ppt_driver.py` | 最小可用原生驱动库 |

### 10.3 `comtest.pptx` 关键 XML（可粘贴核对）

```xml
<!-- 原生文本框 -->
<p:sp>
  <p:nvSpPr><p:cNvPr id="2" name="文本框 1"/><p:cNvSpPr txBox="1"/>...
  <a:bodyPr vert="horz" wrap="square" rtlCol="0"> ... <a:spAutoFit/>
  <a:latin typeface="Arial"    panose="020B0604020202020204" pitchFamily="34" charset="0"/>
  <a:ea    typeface="微软雅黑" panose="020B0503020204020204" pitchFamily="34" charset="-122"/>

<!-- 动画时序树 -->
<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never"
  nodeType="tmRoot"><p:childTnLst><p:seq concurrent="1" nextAc="seek">
  <p:cTn id="2" dur="indefinite" nodeType="mainSeq"> ...
  触发节点: clickEffect / withEffect / afterEffect
  presetID: 1 (Appear) / 2 (Fly) / 10 (Fade)

<!-- Morph 切换 -->
<p:transition spd="slow"
  xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main"
  p14:dur="2000"><p159:morph option="byObject"/></p:transition>
```

---

## 11. 进程残留说明（硬性要求项）

**结论：无残留。**

每次运行结束时脚本独立执行 `tasklist /FI "IMAGENAME eq POWERPNT.EXE"` 复核：

```
--- orphan POWERPNT.EXE check ---
  before run: none
  after  run: none
  ok  no orphan POWERPNT.EXE
  wpp.exe (WPS, user's own session, untouched): [2980]
```

- `try/finally` + 看门狗双保险；即使 COM 调用挂死，看门狗也会在超时后杀进程
- 用户**自己开着的** WPS（`wpp.exe` PID 2980）**全程未受影响** ——
  `DispatchEx` 拉起的是独立实例，崩溃的也只是那一个
- 调查过程中确实出现过 1 次僵尸 `POWERPNT.EXE`（PID 12036），来源是**我早期一次原型脚本
  在绑定失败时没有执行到 `Quit()`**。这个真实事故正是 §3.9 预检机制的由来；
  它随后被 `--reclaim` 清理，并在最终交付脚本中已被彻底防止

---

## 12. 给用户痛点的最终答复

> **"当前 pptx 库导入的文本框等常常都有问题，所以需要原生支持"**

本机**可以**做到原生：

1. **文本框**不再靠猜 —— `Shapes.AddTextbox` 由 PowerPoint 生成，
   `a:bodyPr`、`wrap`、`spAutoFit`、`panose`、`charset` 全部由它算好（§3.3）
2. **动画**用 `Slide.TimeLine.MainSequence.AddEffect` 写入真 `<p:timing>`
   （3 种效果 × 3 种触发全通过，§3.5）
3. **Morph** 用 `SlideShowTransition.EntryEffect = 3954` 写入真 `<p159:morph/>`（§3.4）
4. COM 建完的东西再用 OOXML 精修**不会互相破坏**（§7.2）

唯一需要适应的是：本机 `PowerPoint.Application` 已被 WPS 劫持，
必须走 `POWERPNT.EXE /Automation` + ROT 绑定，并**校验 `Path` 而不是 `Name`**。
这一切已封装进 `ppt_driver.py`，后续 agent 直接 `import` 即可用。

## 5. SVG 图标：直接 AddPicture，PowerPoint 自己转原生

**实测（2026-11-30，本机 16.0）**：`Slide.Shapes.AddPicture("icon.svg", 0, -1, x, y, w, h)` 成功，
存盘后包里同时出现：

```
ppt/media/image2.svg      ← 原始矢量
ppt/media/image1.png      ← PowerPoint 自动生成的栅格兜底
slide1.xml: <asvg:svgBlip r:embed="rId3"/> + <a:blip r:embed="rId4"/>  ← PNG
```

**SVG 是原生支持的**，不需要 Inkscape 转 EMF，也不需要贴位图。

| 做法 | 结果 | 建议 |
|---|---|---|
| `AddPicture(.svg)` | 矢量 + 自动 PNG 兜底，XML 里 `asvg:svgBlip` | **首选** |
| `AddPicture(.png)` | 只有位图，缩放糊 | 仅照片 |
| 原生形状重画图标 | 完全可编辑，但费时易走形 | 只用简单几何图标 |

**注意**：

- 参数是 `AddPicture(filename, LinkToFile=0, SaveWithDocument=-1, Left, Top, Width, Height)`；
  传 `-1` 才会嵌进文件，否则只是外链，换机器就丢。
- 图标插入后是**图片**，改不了颜色；要换色就在 SVG 源里改 `fill`，或改用原生形状。
- 尺寸 24~32pt；`scripts/icon_pick.py` 给的是单色线性 SVG。

## 6. 原生表格：复杂表格的正确回退

`compose_page` 的三线表是**文本框拼的**，够用但不支持合并单元格、也不被其它工具当作表格读取。
复杂表格走原生对象：

```python
shp = drv.add_table(slide, data, left, top, width, height,
                    cn_font="微软雅黑", en_font="Arial", rgb=0x1B1B1B,
                    header=True, header_size=16, size=15)
# data 是二维列表，第一行当表头
```

它内部做了四件事，缺一条就不是三线表：

1. `Shapes.AddTable(rows, cols, ...)` 建原生 `a:tbl`（可合并单元格、可被搜索/读取）；
2. **先把内置样式设成 "No Style, No Grid"**（固定 GUID `{2D5ABB26-0587-4C30-8999-92F81FD0307C}`）——
   不设的话主题样式会一直画竖线和蓝色表头填充，覆盖你自己的设置；
3. 所有单元格 `Fill.Visible = 0`（无填充）、四条边 `Border.Visible = 0`；
4. **三条线不用单元格边框画**，而是用独立横线形状叠在上面。
   原因：单元格边框是**逐格**画的，列边界处会有断口（实测顶线被切成 4 段）。

**选型**：

| 场景 | 用哪个 |
|---|---|
| ≤5 列、无合并、纯文字 | `compose_page` 文本框三线表（好对齐、好改） |
| 需要合并单元格 / 多行 / 要被其它工具读取 | `drv.add_table`（原生） |
