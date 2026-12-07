# S3 · 原生创作与目录先行

> 目标：**用 PowerPoint 自己**建骨架（对象由它创建 → 可编辑），不猜 XML。
> 本手册的命令级实现见 [`scripts/ppt_driver.py`](../scripts/ppt_driver.py) 的 docstring；选型实测依据见 [`docs/03-native-authoring-routes.md`](../../../docs/03-native-authoring-routes.md)。

---

## 1. 为什么必须原生

`python-pptx` 建文本框的根因在方法：它直接写 `<a:bodyPr>` 让 PowerPoint 去解释，但**度量**（字宽、行高、中英文混排的字距、自动换行位置）由 PowerPoint 私有排版引擎计算，库只能猜。结果就是：

- 中文显示成方框或走样（缺 `a:ea` 东亚字体声明）；
- 文本溢出框外或框大得离谱（`spAutoFit` 没设对）；
- 换行位置与 PPT 里看到的不一致（`wrap` 没设）。

**原生通道下这些问题不存在**，因为对象是 PowerPoint 自己生成并保存的，它怎么写我们就得到什么。

**已实测确认**（PowerPoint 16.0 Build 14326 + pywin32）：原生文本框产出带 `txBox="1"`、`<a:ea>`（东亚字体）、`<a:latin>`、`<a:solidFill>`、`<a:bodyPr wrap=...>` 的完整 `<p:sp>`，python-pptx 与 PowerPoint 双向可读。

---

## 2. 顺序：先目录，后内容

**硬规则 · 从目录开始写**。理由：

1. 目录是**结构的实物确认**。目录写错，后面每一页都白写。
2. 目录页一旦定稿，就锁定了 `plan.json` 的 `logical_pages` 顺序，S4 有据可依。
3. 目录页是**评委第一眼看到的"你打算讲什么"**，比封面重要。

### 目录页的三条要求

| 要求 | 做法 |
|---|---|
| 章节名与大纲**逐字一致** | 从 `outline.md` 的 `##` 级标题直接抄，不许改写 |
| 显示**章节号** | `01 / 02 / 03`，与后文章节页同号 |
| **不显示页码** | 目录页不参与逻辑页编号 |

**硬规则**：目录页的章节数 = `plan.json` 里 `role=divider` 的逻辑页数。若不等，说明结构与计划脱节，回 S2/S4。

---

## 3. 建骨架的六个步骤

### 3.1 定画布

16:9 = **960 × 540 pt**（= 13.333 × 7.5 in = 12192000 × 6858000 EMU）。

实测：`PageSetup.SlideWidth/SlideHeight` 设后读回 960×540，`SlideSize = 7`（`ppSlideSizeOnScreen16x9`）。

**硬规则**：全篇一个画布尺寸。改尺寸会让所有母版版式变形。

### 3.1b ⚠️ 最危险的一个坑：WPS 劫持了 `PowerPoint.Application`

**不要用** `win32com.client.Dispatch("PowerPoint.Application")`。

实测：本机 `HKCR\CLSID\{91493441-...}\LocalServer32` 已被 WPS 改写成
`...\Kingsoft\WPS Office\12.1.0.28488\office6\wpp.exe /Automation`，而真正的
`POWERPNT.EXE /AUTOMATION` 被挤到备份值 `.ksobak` 里。三个等价 ProgID 全部落到 `wpp.exe`。

更糟的是 **WPS 冒充 `Name = "Microsoft PowerPoint"`**，所以"检查名字"也拦不住。

后果（实测固定复现）：

- 加动画调用返回成功，但**动画被静默丢弃**；
- 紧接着 `SaveAs` **必然崩溃**，产出 17358 字节的坏 zip；
- 你会以为是自己的 XML 写错了，实际是绑错了应用。

**硬规则**：

```
1. 用 POWERPNT.EXE /Automation 启动（不要 Dispatch ProgID）
2. CoGetActiveObject 拿 IDispatch → QueryInterface(IID_IDispatch)
3. 校验 Application.Path（不是 Name）指向 ...\Microsoft Office\Root\Office16
4. 不匹配就报错退出，绝不"将就着用"
```

`scripts/ppt_driver.py` 已按此实现（晚绑定 + 全位置参数 + Path 校验），**直接用它**。
详见 [`docs/03-native-authoring-routes.md`](../../../docs/03-native-authoring-routes.md) §2。

### 3.1c 另一类静默失败：错位的 `<a:srcRect>`

实测：把 `srcRect` 放到 `<a:blip>` 的**兄弟**位置（正确位置是 `<p:blipFill>` 的子元素），
PowerPoint **能打开、不报错、也不提示修复**，但裁剪被**静默丢弃** —— 打开一看没裁。

**硬规则**：`能打开` ≠ `写对了`。所有 OOXML 精修之后必须做**往返校验**：PowerPoint 打开 → 另存 → 解包 diff，确认你写的东西还在。

### 3.1d 多份文稿并行：可以，而且这是常态

先纠正一个常见误解：**PowerPoint 不是"只能开一份"**。

| 操作 | 进程数 | 该进程里的文稿数 |
|---|---|---|
| 启动 1 次 | 1 | 1 |
| 再启动 1 次 | **仍是 1** | **2** |
| `/x` 强制新实例 ×2 | 仍是 1 | 0（空实例） |

也就是说：**多份文稿各占一个窗口，共用同一个进程**。日常同时改两份 PPT 完全正常，不影响。

**真正的风险只有两个，且都能规避：**

| 风险 | 为什么会出事 | 怎么规避 |
|---|---|---|
| **用 `ActivePresentation` 定位文稿** | 它随窗口切换而变；你以为是 A，实际写进了 B | **永远持有 `open`/`Presentations.Add()` 返回的对象**，不要回头去查 Active |
| **盲抢一个未注册自动化的残留实例** | 那个进程不在 ROT 里，新的 `/Automation` 绑不上（`0x800401E3`） | 启动前确认没有**非本会话**的 POWERPNT；有就报错，不要 `reclaim` 掉别人的窗口 |

**硬规则**：

1. 一份 deck 一个对象，从 `open()`/`new_presentation()` 拿到后一路传下去，**全程不查 `ActivePresentation`**。
2. 多个 deck 并行时，**按路径寻址**：`drv.by_path(path)`、`drv.open_decks()`（驱动库已提供）。
3. 保存用完整路径 `save(pres, path)`，不依赖"当前文稿"。
4. 不要在同一时刻对**同一个 deck** 发起两次写操作——两次写同一文件是竞态，与多开无关。

### 3.1d1 窗口：常显，不要反复闪

**现行策略**：启动后**显式 `Visible = True` 并保持**，全程一个窗口。
理由很直接——反复出现/消失的图标和窗口比"一直开着"更难看，而且用户能看着 deck 一页页搭起来。

| 尝试 | 结果 |
|---|---|
| `Application.Visible = False` | **被拒绝**：`Hiding the application window is not allowed` |
| 独立桌面（`STARTUPINFO.lpDesktop`） | **破坏 COM**：实例不在本会话的 ROT 里，`0x800401E3` |
| 后台线程挪窗/最小化 | **把 PowerPoint 弄崩**：`RPC_S_CALL_FAILED`（它正在 Open/SaveAs） |
| **绑定后立刻 `Visible = True` 一次** | **采用**：一次隐藏→显示的切换，之后不再动它 |
| `ACADECK_HIDE_PPT=1` | 无头运行（CI/批量测试）时用 |

**另一条实测**：`Close()` 之后**改写同一个文件**、再在同一实例里 `Open()`，会让服务器消失
（`RPC_S_SERVER_UNAVAILABLE`）；包本身没坏（新进程能开）。`template_flow` 因此加了
"重开失败就重启实例再开"的处理（`_restart_driver`）。


### 3.1d3 同一路径不要 Open 两次

`Presentations.Open(同一路径)` 第二次会得到**另一份副本**（PowerPoint 允许），
随后 `Save()` 报 `0x80020009`。要重新读写同一个文件，先 `Close()` 再 `Open()`；
批量脚本里用"打开→操作→关闭→再打开"的顺序，别指望复用同一个 Presentation 对象。

### 3.1d2 套件归属：只用 Microsoft PowerPoint，WPS 自动隔离

**策略是硬性的**：acadeck 只驱动 Microsoft PowerPoint。WPS 会把动画**静默丢掉**，然后在 `SaveAs` 上崩（可复现的 17358 字节损坏包）。

但"WPS 在跑"不等于"不能用"——它只是**抢注了 `PowerPoint.Application` 这个 ProgID**，导致 `GetActiveObject` 可能把 WPS 交给你。驱动因此有两道防线：

1. **按窗口绑定（自动隔离）**：绑到的对象 `Path` 含 `Kingsoft`/`WPS` 时，改用 `AccessibleObjectFromWindow(hwnd, OBJID_NATIVEOM)` 直接取**我们刚启动的那个 PID** 的 PowerPoint 对象。ProgID 可以被抢，窗口句柄不能。
2. **隔离失败就停**：明确报错并给出处置——
   > bound to WPS, not Microsoft PowerPoint… Fix: close WPS (wpp.exe) and retry.

   仅当显式设 `ACADECK_ALLOW_WPS=1` 才允许，且日志注明"动画会丢失"。**只适合无动画草稿。**

**守护进程会先告诉你现状**：

```bash
python scripts/ppt_lockd.py suites
# powerpoint: [12345]
# wps       : [62340]
# state     : both
# advice    : PowerPoint 与 WPS 同时在跑。驱动会按窗口绑定到 PowerPoint、隔离 WPS…
```

`state` 取值：`clean` / `ppt-only` / `both` / `wps-only`（`wps-only` 返回码 1，提示关闭 WPS）。

**实测**：`wpp.exe` 运行时执行 `deck_ops.py clone`，成功绑定 PowerPoint、克隆并落盘（10 页），无孤儿进程。

### 3.1e 跨会话仲裁：一个文件锁守护

多份文稿在同一进程里并行没问题（见 §3.1d），但**两个会话/两个 agent 同时驱动同一个 PowerPoint 服务器**是真冲突：它们共享 `Presentations`，谁激活谁就抢走上下文。

靠"约定"解决不了——对话之间没有通信。所以用一个**进程外的锁**：

```bash
python scripts/ppt_lockd.py status           # 谁在占
python scripts/ppt_lockd.py hold --owner X   # 前台守护：持有并心跳
python scripts/ppt_lockd.py release          # 释放（非本人持有会拒绝）
```

锁文件在 `%LOCALAPPDATA%\acadeck\locks\powerpoint.json`（可用 `ACADECK_LOCK_DIR` 覆盖），内容含 `pid / host / owner / deck / acquired_at / heartbeat`。

三条机制：

1. **原子创建**（`O_CREAT|O_EXCL`）——只有一个人能拿到。
2. **心跳续期**——长期构建期间每 60s 刷新一次，避免被判陈旧。
3. **陈旧回收**——PID 已死或心跳超时（默认 30 分钟）就自动接管，不会因为一个崩掉的会话把所有人锁死。

**驱动已内置**：`PowerPointDriver()` 在 `start()` 末尾自动取租约，`quit()` 里释放，并起一个后台线程续心跳。

- 取不到就**明确报错**（不是干等）：`PowerPoint is leased by another session...`
- 超时可配：`ACADECK_LEASE_TIMEOUT=600`（秒）
- 确实要绕过：`ACADECK_NO_LEASE=1` 或 `PowerPointDriver(lease=False)`

**它不做什么**：绝不碰用户手开的 PowerPoint 窗口，只串行化本技能的自动化客户端。

### 3.2 导入模板（有模板时）

**非 16:9 模板的归一有取舍**：`fit="stretch"` 铺满但会把 logo 拉变形（4:3→16:9 横向 ×1.33），
`fit="uniform"` 不变形但左右留白。有校徽/印章用 `uniform`，纯文字版式才用 `stretch`。
**归一后必须渲染看图**——实测只看 XML 会漏掉"校徽被压扁"。详见 `docs/04-templates-and-compatibility.md` §8。

```
打开模板 → SaveAs 到 work/deck.pptx → 删除模板里的示例页
```

**硬规则 · 用 SaveAs 克隆，不要新建后"套用"**。原因：母版、版式、主题色、自定义字体都在模板包里，`SaveAs` 是唯一能完整带走它们的方式。

**硬规则 · 删页要在改内容之前**。顺序：加/删/重排 → 再填内容。反了会把已改的内容克隆进新页。

没有模板时：从空白 presentation 开始，先建母版与 3~5 个版式（标题页 / 章节页 / 内容页 / 图文页 / 结论页），**再**写内容。

### 3.2b 两个必踩的颜色/文字坑（实测）

**坑 1 · COM 的 `.RGB` 是 BGR，不是 RGB。**

设计稿里的 `#C00000`（红）直接传进 `ForeColor.RGB`，PowerPoint 会读成蓝色。实测渲染出来是淡紫蓝色块。

```python
def ole(hex_rgb: int) -> int:
    """0xRRGGBB (design hex) -> OLE colour for COM (BGR)."""
    r = (hex_rgb >> 16) & 0xFF
    g = (hex_rgb >> 8) & 0xFF
    b = hex_rgb & 0xFF
    return (b << 16) | (g << 8) | r
```

**硬规则**：任何颜色跨进 COM 之前都要过这个函数。`ppt_driver` 的 `rgb` 参数文档写明"OLE colour, which is BGR；`0x0000FF` 是纯红"。

**坑 2 · `Shapes.AddShape` 的文字是白色。**

形状自带主题样式，文字默认白色。在浅色底上等于隐形（实测：`激光器 / 透镜 / 测量段 L` 全部看不见）。

**硬规则**：给形状加文字时，必须显式设四项，否则白字+折行：

```python
tf = shp.TextFrame
tf.WordWrap = 0                                  # 短标签不要折行
tf.MarginLeft = tf.MarginRight = 0
tf.MarginTop = tf.MarginBottom = 0
rng = tf.TextRange
rng.Font.Size = 15
rng.Font.Color.RGB = ole(0x1B1B1B)               # 别忘了这个
rng.Font.NameFarEast = "微软雅黑"
rng.Font.NameAscii = "Arial"
rng.ParagraphFormat.Alignment = 2                # 居中
```

### 3.3 定字体：中西文分开设

- 西文：`Font.NameAscii`（建议 Arial / Calibri / Helvetica，APS 推荐无衬线）
- 中文：`Font.NameFarEast`（建议 思源黑体 / 微软雅黑）

**硬规则**：**两处都要设**。只设 `NameAscii` 时中文会回退到默认宋体，看起来"不是同一个设计"。

实测：`Font.NameFarEast = "微软雅黑"` 被接受，产出 `<a:ea typeface="微软雅黑"/>`。

### 3.4 文本框：三件事

1. `TextFrame2.WordWrap = True`（允许换行）；单行标题可关。
2. `TextFrame2.AutoSize`：正文用"调整形状以适应文字"，公式用 `wrap="none"` + `spAutoFit`（见 `06-figures-and-formulas.md` §4.3）。
3. 内边距清零（`MarginLeft/Right/Top/Bottom = 0`）——**否则文字永远不会和旁边的形状对齐**。

**硬规则**：文本框内边距必须显式清零。这是"看起来不齐"的第一大来源。

### 3.5 目录页与章节页

- 目录：一列章节名 + 左侧大号 `01/02/03`，细线分隔，**不要卡片框**。
- 章节页：巨号章节数字（≥120pt）+ 章节名 + 一条 1pt 细线。
- 两者共用同一套坐标，保证切换时不跳动。

### 3.6 落盘与首批校验

每建完一批（建议 5~8 页）：

1. `SaveAs` 到 `work/deck.pptx`（**同一个文件名，增量覆盖**）。
2. 跑 `python scripts/verify_deck.py work/deck.pptx`。
3. 跑 `python scripts/dump_text.py work/deck.pptx -o work/text-dump.md`，肉眼扫一眼文字。
4. 有问题就地改，不要攒到最后。

---

## 4. 动画：用 COM 的正式接口，不要手写 XML

实测通过的接口：

| 目的 | 接口 | 实测值 |
|---|---|---|
| 加对象动画 | `Slide.TimeLine.MainSequence.AddEffect(Shape, EffectType, Level, Trigger)` | `EffectType` 直接用 `msoAnimEffect*` 数值（Appear=1, Fly=2, Fade=10） |
| 触发方式 | `Effect.Timing.TriggerType` | 1 = on click，2 = with previous，3 = after previous |
| 时长 | `Effect.Timing.Duration` | 秒 |
| **平滑切换（Morph）** | `Slide.SlideShowTransition.EntryEffect` | **`ppEffectMorphByObject = 3954`** |
| 切换时长 | `Slide.SlideShowTransition.Duration` | 秒 |

### ⚠️ Morph 的枚举值

**`ppEffectMorphByObject` 是 3954，不是网上流传的 3774。** 实测：本机构建（PowerPoint 16.0 Build 14326）下 `EntryEffect = 3774` 会抛 `DISP_E_EXCEPTION / 0x80070057`（"发生意外"），而 3954 正常接受并读回。

**硬规则**：不要凭记忆写枚举值。先读回，再写；写完**必须读回确认**。读不回就报错，不要静默继续。

产出核验（实测）：`EntryEffect=3954` 会写成

```xml
<p:transition spd="slow" p14:dur="2000"><p159:morph option="byObject"/></p:transition>
```

这与参考件 [2] 全部 52 页的写法**完全一致**：走的是 PowerPoint 自己的正规路径。

Morph 的三个粒度（`MorphOption`）：

| 值 | 枚举 | 语义 | 什么时候用 |
|---|---|---|---|
| 3954 | `BY_OBJECT` | 按对象配对（默认） | 99% 的情况 |
| 3955 | `BY_WORD` | 按词配对 | 同一段文字要逐词替换（极少用） |
| 3956 | `BY_CHAR` | 按字符 | 打字机效果 |

### 驱动库可用接口（`scripts/ppt_driver.py`）

不要自己拼 COM 调用，用这层封装（实测通过）：

```
with PowerPointDriver() as drv:
    pres  = drv.new_presentation(13.333, 7.5)
    slide = drv.add_slide(pres, SlideLayout.BLANK)
    box   = drv.add_textbox(slide, left, top, width, height, text, size=24,
                            name_ascii="Arial", name_far_east="微软雅黑")
    drv.add_effect(slide, box, AnimEffect.FADE, AnimTrigger.AFTER_PREVIOUS, duration=0.3)
    drv.set_morph(slide, MorphOption.BY_OBJECT, duration=0.8)
    drv.morph_pair(pres, ["!!k-rig"], from_slide=1, to_slide=2)   # 显式配对
    drv.save(pres, "work/deck.pptx", SaveFormat.PPTX)
```

常用枚举：`AnimEffect.{APPEAR=1, FLY=2, FADE=10}`、`AnimTrigger.{ON_CLICK=1, WITH_PREVIOUS=2, AFTER_PREVIOUS=3}`、`SaveFormat.{PPTX=24, PDF=32, PNG=18, MP4=39}`、`SlideLayout.{TITLE=1, TITLE_AND_CONTENT=2, BLANK=12}`。

**切换的 COM 值不要猜**：`EntryEffect.FADE = 1793`、`CUT = 257`（`3844` 想要 appear 会被**静默改写**成 257；`3774` 想要 morph 会被拒）。
完整实测表在 `data/com_entry_effects.json`，含"请求值 vs 实际落地"与对应 XML。任何新值都必须先 probe 再写进脚本。

混合精修：`inject_gradient_fill()` 等见 `_rewrite_slide()`；校验用 `verify_pptx()` 返回 `PptxReport`。

### 动画词表仍然要查

COM 的 `EffectType` 数值与 `p:cTn/@presetID` 不是同一套编号。要写"某个具名效果"时，仍须查 `data/animation_presets.json` 并用 `mso_effect_id` 字段。**不要在两个编号体系之间猜映射。**

---

## 5. 混合路线：COM 建骨架，OOXML 精修

实测结论（关键）：**两步走不会互相破坏。**

已验证的完整链路：

1. COM 建形状 + 加动画 + 设 Morph，`SaveAs` → 得到原生骨架。
2. 解包，改 XML：加渐变填充、注入 `srcRect` 裁剪、追加自定义 `extLst`。
3. 重打包。
4. **PowerPoint 打开：无"需要修复"提示**，形状数与动画数不变，`p:cNvPr` 与 `p:cTn` 的 id 全部保持不变。

**硬规则 · 精修只做"加法"**：
- 可以：换 `solidFill`→`gradFill`、加 `srcRect`、追加 `p:ext`。
- 不要：增删形状、改 `p:cNvPr@id`、重排 `p:cTn@id`、动 `p:timing` 的树结构。

理由：id 是动画引用的锚点，改了 id 动画就指空（变成静默失败）。

**硬规则 · 精修后必须回读**：再跑一次 `verify_deck.py`，确认 `timing-dangling` 为 0。

---

## 6. 进程卫生

COM 自动化最脏的失败是**留下孤儿 POWERPNT.EXE**，下次运行会绑到那个僵尸实例上，出现"改了没反应"。

**硬规则**：

1. **窗口只切一次**：绑定后 `Visible = True` 并保持，之后不再动它（§3.1d1）；反复显示/隐藏才会在桌面上闪。
   无头运行用 `ACADECK_HIDE_PPT=1`，调试想看着跑用 `ACADECK_SHOW_PPT=1`。
2. `SaveAs` 后 `Presentation.Close()`；全部完成 `Application.Quit()`。
3. `try/finally` 保证异常时也 Quit。
4. 结束前检查进程：本会话之前没有 `POWERPNT.EXE`，结束后也应当没有。
5. **不要动用户自己开着的 WPS/PowerPoint 实例**。绑定前先确认没有已存在的实例，或显式绑定到你新建的那个。

实测：按上述流程跑完，"no orphan POWERPNT.EXE" 通过。

---

## 7. S3 完成判据

- [ ] `work/deck.pptx` 能打开，无修复提示
- [ ] 画布 16:9（960×540 pt）
- [ ] 模板的母版/版式/主题色已带过来（有模板时）
- [ ] 目录页章节与 `outline.md` 逐字一致，章节数 = `divider` 逻辑页数
- [ ] 中西文字体都已设置（`<a:ea>` 与 `<a:latin>` 都存在）
- [ ] 文本框内边距已清零
- [ ] `verify_deck.py` 0 阻塞
- [ ] 无孤儿 POWERPNT.EXE
- [ ] 每次落盘都是同一个 `work/deck.pptx`（增量，不新建）

**注入公式必须带 `--verify`**：

```bash
python scripts/inject_omml.py deck.pptx -o out.pptx --slide 3        --marker "{{EQ1}}" --latex "T=2\pi\sqrt{L/g}" --verify
```

`--verify` 会用 PowerPoint 回开一次；打不开就返回 3，并提示退回 `ops.text_formula()`。
"""

## 窗口策略（现行）

| 行为 | 默认 | 说明 |
|---|---|---|
| 保持 PowerPoint 运行 | **有稿子时是** | 只要还有我们打开的稿子就保留（复用快）；**一份都不剩就退出应用**，避免留下没有文档的灰色空窗口 |
| `ACADECK_CLOSE_PPT=1` | 强制退出 | 测试组用；正常交互不需要 |
| 复用已打开的同一文件 | **是** | 按 `FullName` 匹配，不新开窗口 |
| 窗口显示 | **普通视图 + 60% 缩放** | 左侧缩略图列出**已建的所有页**，主视图停在正在编辑的那一页（编第 5 页时前 4 页都看得见） |
| 新增页/打开时激活窗口 | 逐页建时**是** | `page_session.py` 默认开启；测试用 `ACADECK_HIDE_PPT=1` 静默 |
| 无界面运行 | `ACADECK_HIDE_PPT=1` | 不显示窗口 |

实测：冷启动 5.6 秒，复用 0.9 秒；反复开关会打断用户操作。

## 每页收尾三件事（不做就是半成品）

1. `ops.strip_placeholders(drv, slide)` —— 删掉**没有文字**的占位符。
   留着它们，编辑视图里就会显示"单击此处添加标题"，截图交上来像没做完；
2. `ops.fit_text(drv, slide)` —— 把文本框缩到文字实际大小（单行才收宽度）；
3. `ops.page_numbers` 或确认本页页码域正常。

判据：`score_layout` 的 `empty-placeholder` / `textbox-oversized` 都归零。
