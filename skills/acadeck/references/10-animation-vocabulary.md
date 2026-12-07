# 10 · 动画与切换词表使用手册

> 面向执行 agent。读完这一份，你应该能用 `data/*.json` 写出**能被 PowerPoint 正确播放、能被回读校验**的
> `p:timing` 与 `p:transition`，并且知道哪些事**不能靠猜**。
>
> 本文件配套的三份数据文件都是**生成物**，不要手改：
> `data/animation_presets.json`（203 条对象动画）、`data/transitions.json`（48 条整页切换）、
> `data/filter_vocabulary.json`（`p:animEffect@filter` 词表）。
> 生成器 `scripts/build_vocab.py`，校验器 `scripts/verify_vocab.py`。

---

## 0. 为什么需要这份词表（规范到底缺了什么）

ECMA-376 / ISO-IEC 29500 的 `pml.xsd` 把动画的类型系统留成了空洞，三处原文如下：

| 位置 | 规范写法 | 后果 |
|---|---|---|
| `CT_TLCommonTimeNodeData` | `@presetID` 是 `xsd:int` | 数字 22 不等于"擦除"，规范没说 22 是什么 |
| `CT_TLCommonTimeNodeData` | `@presetSubtype` 是 `xsd:int` | 方向/变体编码完全私有，且**按 presetID 各自定义** |
| `ST_TLTimeNodePresetClassType` | 只有 `entr`/`exit`/`emph`/`path`/`verb`/`mediacall` 六个枚举 | 只有类别，没有"哪个效果" |
| `CT_TLAnimateEffectBehavior` | `@filter` 是 `xsd:string` | `"wipe(down)"` 这类字符串没有任何约束或枚举 |
| `CT_SlideTransition` | 只枚举 21 个切换子元素 | PowerPoint 画廊有 48 个，其余在 p14/p15/p159 扩展里 |

所以"哪个 presetID 是飞入"**不在规范里**，只能从 PowerPoint 真正写出的文件里逆向。
本项目把这份逆向结果固化在 `data/` 下，`scripts/build_vocab.py` 负责从 ppt-master 的两张
PowerPoint-authored 表重新生成，`scripts/verify_vocab.py` 负责自洽 + schema 校验。

数据来源（构建时逐个校验过）：

| 数据 | 一手来源 |
|---|---|
| 203 条对象预设 | `C:\Users\ernes\.dsh\skills\ppt-master\scripts\pptx_animation_presets.json`（每条的 `row_xml` 是 PowerPoint 亲手写出的 `p:cTn` 行），由同目录 `pptx_animations.py:_load_native_animations()` 加载并逐条核对三元组 |
| 48 条切换 | 同目录 `pptx_transitions.py` 的 `_TRANSITION_SPECS` / `_TRANSITION_KEYS_BY_CATEGORY` / `_TRANSITION_EFFECT_OPTIONS` |
| 交叉验证 | 参考件 `pt(1).pptx` 解包后的 52 页 slide XML（`.recon/pt/ppt/slides/`） |
| 元素/属性合法性 | ISO/IEC 29500-4:2016 `pml.xsd`（`--pml-xsd`，见 §11） |

---

## 1. 三份数据怎么读

### 1.1 `data/animation_presets.json`

顶层：`counts`（203 = 53 进入 / 33 强调 / 64 路径 / 53 退出）、`class_map`、`confidence_policy`、
`family_rule`、`skeleton_convention`、`coverage`（明确排除什么）、`deck_evidence`、
`compatibility_aliases`（29 个旧短名 → 规范键）、`presets[]`。

每条记录的关键字段：

| 字段 | 用法 |
|---|---|
| `key` | 规范键名（`entrance_fly`）；**程序里只认它**，不要拼 `preset_id` |
| `class` | `entr`/`emph`/`exit`/`path`，直接写进 `p:cTn@presetClass` |
| `preset_id` / `preset_subtype` | 写进 `@presetID` / `@presetSubtype`（方向型见 §5） |
| `triple` | `(entr,2,4)`，日志/断言用的稳定标识 |
| `name_en` / `name_zh` | 显示用。`name_zh` 可能为 `null`（46 条），见 §9 |
| `family` / `mechanisms` | 机制分类（`fade`/`wipe`/`mask`/`translate`/`scale`/`rotate`/`color`/`path`/`3d`/`visibility`/`composite`），用于按"想要什么视觉"检索 |
| `filter` / `filters` | 该行用到的 `p:animEffect@filter` 值（可为空数组） |
| `default_duration_ms` | PowerPoint 默认时长；`null` 表示该行本身不带 `dur`（时长由上层调度给） |
| `effect_options` | 该效果支持的 Effect Options（`direction`/`amount`/…），值域来自源表 |
| `xml_skeleton` | **最小可用的 `p:cTn` 行**，单行 XML，`spid="{SPID}"` 为占位符 |
| `xml_root` / `xml_namespace` | `cTn` / pml 命名空间，校验器据此断言 |
| `subtype_rule` / `subtype_map` | `direction_bitmask`(10) / `other`(26) / `unknown`(2) / `fixed`(165)，见 §5 |
| `subtype_by_option` | **选项值 → subtype 的精确表**（如 `{"direction":{"up":1,"right":2,"down":4,"left":8}}`） |
| `option_variants` | 每个选项值对应的**完整 PowerPoint-authored 行**（含 filter / 行为树 / 骨架），132 条 |
| `subtype_map_derivation` | `direct`（四个基数方向都出现）/ `solved_from_corners`（由斜向解出，strips） |
| `subtype_variants` | 参考件里实测到的其它 subtype（含 filter 与出现次数），仅作**旁证** |
| `observable` | 一句话"播起来是什么样"（中文，`inferred`） |
| `appears_in_deck` / `deck_usage_count` / `deck_slides` | 参考件里的实测证据 |
| `confidence` / `field_confidence` | 口径见 §1.4 |

最小读取示例：

```python
import json, pathlib
VOCAB = json.loads(pathlib.Path("skills/acadeck/data/animation_presets.json").read_text(encoding="utf-8"))
BY_KEY = {p["key"]: p for p in VOCAB["presets"]}

def row_for(key, spid, start="after-previous"):
    p = BY_KEY[key]                      # KeyError = 立刻失败，不要 fallback
    xml = p["xml_skeleton"].replace("{SPID}", str(spid))
    node_type = {"on-click": "clickEffect", "with-previous": "withEffect",
                 "after-previous": "afterEffect"}[start]
    xml = xml.replace('nodeType="afterEffect"', f'nodeType="{node_type}"')
    return p, xml
```

### 1.2 `data/transitions.json`

顶层：`counts`（48，`by_gallery` 12/29/7、`by_namespace` 16/20/11/1、`iso_standard` 16）、
`iso_standard`（21 个 ISO 元素 + 哪些可达）、`option_encoding_conventions`、`deck_evidence`、
`compatibility_aliases`、`transitions[]`。

每条记录的关键字段：

| 字段 | 用法 |
|---|---|
| `key` / `gallery` | 画廊键与分组（`subtle`/`exciting`/`dynamic_content`） |
| `namespace` / `namespace_uri` | `p` / `p14` / `p15` / `p159`；**决定要不要 MCE 包裹** |
| `element` / `attrs` | 真正写进 XML 的元素名与属性（`element` 常与 `key` 不同，如 `box`→`zoom`、`clock`→`wheel`） |
| `is_iso` / `iso_element` / `iso_elements_reachable` | 是否 ISO 标准内；`shape` 可经 Effect Options 切换 circle/diamond/plus |
| `requires_mc_alternatecontent` / `fallback` | 扩展效果必须 `mc:AlternateContent` + `mc:Fallback` 里的 `p:fade` |
| `default_duration` | 生成器默认 0.4s（不是 PowerPoint 的每效果默认值） |
| `effect_options` / `option_encoding` | 选项契约 + **落盘方式**（token 还是 boolean、写到哪个属性） |
| `option_variants` | 每个选项组合会切到哪个元素/命名空间（如 `clock` + `style=wedge` → `p:wedge`） |
| `xml_skeleton` | 可直接插入的片段：ISO 效果是一个 `p:transition`；扩展效果是 MCE 包裹 |
| `spd` | 骨架里写 `spd="med"`（PowerPoint 实测 101 处 `spd="med"`；ISO 默认是 `fast`） |
| `deck_conformance` | morph 与参考件逐项比对的结果（element/prefix/attrs/fallback 全 true） |

### 1.3 `data/filter_vocabulary.json`

`filters[]` 每条：`filter`（完整字符串）、`base`、`arg`、`kind`（`fade`/`wipe`/`mask`/`image`）、
`semantics_zh`、`transition_attrs`（`in`/`out`）、`used_by`（哪些 preset 用它）、
`deck_hits`、`in_ppt_master` / `in_reference_deck`、`confidence`。
`syntax` 段给出观测到的文法：`<family>` 或 `<family>(<arg>)`，并列出全部 arg 取值。

**重要**：`filter` 与 `presetID` 是两套独立信息。同一个 `fade` 滤镜既用于进入也用于退出，
靠 `p:animEffect@transition="in"|"out"` 区分；`wipe(down)` 与 `wipe(up)` 是同一 presetID 22 的两个方向。

### 1.4 confidence 口径（必须理解，否则会误用）

记录级 `confidence` **只描述 OOXML 契约**（三元组、行为树、骨架、命名空间、元素/属性）：

* `verified` = 全部来自 PowerPoint-authored 行，且构建时从序列化后的 `p:cTn` 重新断言过三元组。
  本数据集 251/251（203+48）都是这一类——因为"规范缺失的那部分"正是这些三元组。
* `inferred` = 没有一手证据、只做语义解释的字段。

字段级看 `field_confidence`：

| 字段 | 状态 |
|---|---|
| `triple` / `xml_skeleton` / `name_en` / `filter` / `behavior_tree` / `namespace` / `element` | `verified` |
| `name_zh` | 206/251 有值，**全部 `inferred`**；45 条为 `null` |
| `observable` | 251/251 `inferred`（是对行为树的解释，不是 PowerPoint 存的字符串） |

> 为什么 `name_zh` 全是 `inferred`：本机 PowerPoint 的中文资源
> （`C:\Program Files\Microsoft Office\root\Office16\2052\PPINTL.DLL`）是打包/压缩过的，
> `LoadStringW` 对全部 id 返回 0，无法机读；因此中文名只能标 `inferred`，拿不准的一律 `null`。
> **程序逻辑禁止依赖 `name_zh`**（它只用于人看的报告）；显示名回退顺序：`name_zh or name_en or key`。

---

## 2. 三条铁律

**铁律 1 — 不要凭名字猜三元组。**
`entrance_zoom` 的 `presetID` 从表里查；`exit_fade` 与 `entrance_fade`
**共用** `presetID=10`，只靠 `presetClass` 区分。任何"按名字推断 presetID"的代码都是错的。
先 `BY_KEY[key]`，查不到就抛错。

**铁律 2 — 未知即失败，不降级。**
不认识的 key、不认识的 `filter`、不认识的 `presetClass`、表里没有的三元组：**报错并停止**。
不要"退化成 fade"、不要"用第一个 entrance 代替"。唯一例外是 `presetClass="mediacall"` 与 `"verb"`：
它们是媒体/ OLE 命令节点，**按设计不在本表内**，识别后应跳过而不是报错（见 §8.7）。

**铁律 3 — 写前先查表，写后先回读。**
写 `p:timing` 前：从 `animation_presets.json` 取 `xml_skeleton` 与三元组；
写 `p:transition` 前：从 `transitions.json` 取 `namespace`/`element`/`attrs`。
写完后**必须回读**：解析自己写出的 XML，核对 `presetClass/presetID/presetSubtype`、
`spTgt@spid` 是否存在、`p:cTn@id` 是否唯一、MCE 的 `Requires` 前缀是否已声明。
PowerPoint 对很多错误是**静默容忍**的（见 §8），不报错不等于对。

---

## 3. 从一条 skeleton 到能播的一页

### 3.1 整页骨架（结构与参考件一致）

`p:timing` 必须是 slide 的**最后一个**结构子元素（顺序：`p:cSld` → `p:clrMapOvr` → `p:transition` → `p:timing` → `p:extLst`）。
参考件 52 页全部是 `cSld, clrMapOvr, AlternateContent[, timing]` 这个顺序。

```xml
<p:timing>
  <p:tnLst>
    <p:par>
      <p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot">
        <p:childTnLst>
          <p:seq concurrent="1" nextAc="seek">
            <p:cTn id="2" dur="indefinite" nodeType="mainSeq">
              <p:childTnLst>
                <!-- 一个 <p:par> = 一个"点击组"，cond delay="indefinite" 表示等点击 -->
                <p:par>
                  <p:cTn id="3" fill="hold">
                    <p:stCondLst><p:cond delay="indefinite"/></p:stCondLst>
                    <p:childTnLst>
                      <!-- 组内第一段：delay=0，紧跟点击 -->
                      <p:par>
                        <p:cTn id="4" fill="hold">
                          <p:stCondLst><p:cond delay="0"/></p:stCondLst>
                          <p:childTnLst>
                            {ROW}   <!-- 见 §3.2，nodeType="clickEffect" 或 "withEffect" -->
                          </p:childTnLst>
                        </p:cTn>
                      </p:par>
                      <!-- 组内后续段：cond delay = 前一段的累计偏移（ms） -->
                      <p:par>
                        <p:cTn id="9" fill="hold">
                          <p:stCondLst><p:cond delay="500"/></p:stCondLst>
                          <p:childTnLst>
                            {ROW} <!-- nodeType="afterEffect" -->
                          </p:childTnLst>
                        </p:cTn>
                      </p:par>
                    </p:childTnLst>
                  </p:cTn>
                </p:par>
              </p:childTnLst>
            </p:cTn>
            <p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst>
            <p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst>
          </p:seq>
        </p:childTnLst>
      </p:cTn>
    </p:par>
  </p:tnLst>
  <!-- 只在需要"按段落/按级别"构建时才写 bldLst，见 §6 -->
</p:timing>
```

规则：

* `p:cTn@id` 在**整页内唯一**，从 1 开始递增；`p:tnLst` 根可以是 `p:par` 包 `tmRoot`（参考件即如此）。
* `p:seq` 需要 `prevCondLst`/`nextCondLst`（`onPrev`/`onNext` + `p:sldTgt`）。
* 有动画的页 **必须**有 `tmRoot` + `mainSeq`；只有媒体命令的页（参考件 slide10/11）只有 `mainSeq` + `p:video`。
* 行为树的子 `p:cTn`（`p:cBhvr/p:cTn`）的 `dur` 之和/偏移应与行 `dur` 自洽；`entrance_appear` 例外（永远 1ms）。

### 3.2 四类各一个最小模板

以下模板**逐字来自** `animation_presets.json` 的 `xml_skeleton`（仅把 `{SPID}` 展开、加了缩进）。
`nodeType="afterEffect"` 是源表的原样值，**必须按 §4 改成实际 Start 模式**。

**进入 `entrance_fade`（entr,10,0，500ms，filter=fade）**

```xml
<p:cTn id="5" presetID="10" presetClass="entr" presetSubtype="0" fill="hold" grpId="0" nodeType="clickEffect">
  <p:stCondLst><p:cond delay="0"/></p:stCondLst>
  <p:childTnLst>
    <p:set>
      <p:cBhvr>
        <p:cTn id="6" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>
        <p:tgtEl><p:spTgt spid="12"/></p:tgtEl>
        <p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst>
      </p:cBhvr>
      <p:to><p:strVal val="visible"/></p:to>
    </p:set>
    <p:animEffect transition="in" filter="fade">
      <p:cBhvr><p:cTn id="7" dur="500"/><p:tgtEl><p:spTgt spid="12"/></p:tgtEl></p:cBhvr>
    </p:animEffect>
  </p:childTnLst>
</p:cTn>
```

**强调 `emphasis_teeter`（emph,32,0，1000ms，5 段 animRot）** — 时长可缩放，内部相对比例必须保留：

```xml
<p:cTn id="5" presetID="32" presetClass="emph" presetSubtype="0" fill="hold" grpId="0" nodeType="withEffect">
  <p:stCondLst><p:cond delay="0"/></p:stCondLst>
  <p:childTnLst>
    <p:animRot by="120000">
      <p:cBhvr><p:cTn id="6" dur="100" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>
        <p:tgtEl><p:spTgt spid="12"/></p:tgtEl>
        <p:attrNameLst><p:attrName>r</p:attrName></p:attrNameLst></p:cBhvr>
    </p:animRot>
    <p:animRot by="-240000">
      <p:cBhvr><p:cTn id="7" dur="200" fill="hold"><p:stCondLst><p:cond delay="200"/></p:stCondLst></p:cTn>
        <p:tgtEl><p:spTgt spid="12"/></p:tgtEl>
        <p:attrNameLst><p:attrName>r</p:attrName></p:attrNameLst></p:cBhvr>
    </p:animRot>
    <!-- 其余 3 段结构相同，delay 依次 400/600/800，by 依次 240000/-240000/120000 -->
  </p:childTnLst>
</p:cTn>
```

**退出 `exit_fade`（exit,10,0，500ms）** — 注意 `transition="out"`，且 `set` 放在**最后**把 visibility 置 `hidden`：

```xml
<p:cTn id="5" presetID="10" presetClass="exit" presetSubtype="0" fill="hold" grpId="0" nodeType="afterEffect">
  <p:stCondLst><p:cond delay="0"/></p:stCondLst>
  <p:childTnLst>
    <p:animEffect transition="out" filter="fade">
      <p:cBhvr><p:cTn id="6" dur="500"/><p:tgtEl><p:spTgt spid="12"/></p:tgtEl></p:cBhvr>
    </p:animEffect>
    <p:set>
      <p:cBhvr>
        <p:cTn id="7" dur="1" fill="hold"><p:stCondLst><p:cond delay="499"/></p:stCondLst></p:cTn>
        <p:tgtEl><p:spTgt spid="12"/></p:tgtEl>
        <p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst>
      </p:cBhvr>
      <p:to><p:strVal val="hidden"/></p:to>
    </p:set>
  </p:childTnLst>
</p:cTn>
```

**动作路径 `path_circle`（path,1,0，2000ms）** — `origin="layout"`、`pathEditMode="relative"`，坐标是相对比例：

```xml
<p:cTn id="5" presetID="1" presetClass="path" presetSubtype="0" accel="50000" decel="50000" fill="hold" grpId="0" nodeType="afterEffect">
  <p:stCondLst><p:cond delay="0"/></p:stCondLst>
  <p:childTnLst>
    <p:animMotion origin="layout" pathEditMode="relative"
      path="M 0 0 C 0.069 0 0.125 0.056 0.125 0.125 C 0.125 0.194 0.069 0.25 0 0.25 C -0.069 0.25 -0.125 0.194 -0.125 0.125 C -0.125 0.056 -0.069 0 0 0 Z">
      <p:cBhvr><p:cTn id="6" dur="2000" fill="hold"/><p:tgtEl><p:spTgt spid="12"/></p:tgtEl>
        <p:attrNameLst><p:attrName>ppt_x</p:attrName><p:attrName>ppt_y</p:attrName></p:attrNameLst></p:cBhvr>
    </p:animMotion>
  </p:childTnLst>
</p:cTn>
```

要点：

* 路径类只允许 `p:animMotion`，**不要**再加 `p:set`/`p:anim` 去模拟动画。
* `path` 是 SVG path 语法，但坐标系是**相对于形状尺寸的比例**（0.25 = 幻灯片宽度的 1/4），`ptsTypes` 可空。
* 退出类必须是"先视觉后 `set`"，`set` 的 `delay` ≈ `dur - 1`；进入类是"先 `set` 后视觉"，`delay=0`。

### 3.3 占位符与 id 规则

| 占位符 | 处理 |
|---|---|
| `{SPID}` | 换成目标形状的整数 id（`p:cNvPr@id`）。同一行出现多次，**必须替换全部** |
| `p:cTn@id`（5,6,7…） | 模板里的 id 只在行内连续；写入时**整页重编号**，保持唯一与递增 |
| `grpId` | 保持 `0` 即可（PowerPoint 自己写 0） |

校验器会断言：骨架能解析、根元素是 `p:cTn`、骨架里的三元组与表一致、`{SPID}` 仍在。

---

## 4. Start 三种模式：`nodeType` × `cond delay`

| Start | 行 `p:cTn@nodeType` | 行 `p:cond@delay` | 外层结构 | 语义 |
|---|---|---|---|---|
| 单击时（on-click） | `clickEffect` | `0` | 新建一个 `par`，其 `cTn` 带 `cond delay="indefinite"` | 等用户点一下才开始 |
| 与上一动画同时（with-previous） | `withEffect` | `0` | 复用当前点击组的 `delay=0` 段 | 与同组上一行动画**同时**开始 |
| 上一动画之后（after-previous） | `afterEffect` | `0`（偏移放在外层 `par`） | 新建同组内 `par`，`cond delay="<上一段时长+用户 delay>"` | 上一段播完再开始 |

参考件实测（`slide20.xml`）：

```xml
<!-- 点击组：等点击 -->
<p:par><p:cTn id="3" fill="hold"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst>
  <p:childTnLst>
    <!-- 段 1：delay=0，两条同时 -->
    <p:par><p:cTn id="4" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst>
      <p:childTnLst>
        <p:par><p:cTn id="5" presetID="22" presetClass="entr" presetSubtype="2" nodeType="clickEffect">…</p:cTn></p:par>
        <p:par><p:cTn id="8" presetID="22" presetClass="entr" presetSubtype="2" nodeType="withEffect">…</p:cTn></p:par>
      </p:childTnLst></p:cTn></p:par>
    <!-- 段 2：偏移 500ms，接在段 1 之后 -->
    <p:par><p:cTn id="11" fill="hold"><p:stCondLst><p:cond delay="500"/></p:stCondLst>
      <p:childTnLst>
        <p:par><p:cTn id="12" presetID="10" presetClass="entr" presetSubtype="0" nodeType="afterEffect">…</p:cTn></p:par>
        <p:par><p:cTn id="15" presetID="10" presetClass="entr" presetSubtype="0" nodeType="withEffect">…</p:cTn></p:par>
      </p:childTnLst></p:cTn></p:par>
  </p:childTnLst></p:cTn></p:par>
```

统计（52 页参考件）：`withEffect` 35、`clickEffect` 28、`afterEffect` 9，全部 `cond delay="0"`，
**偏移一律写在外层 `par` 的 `cond delay` 上**——这是最常见的写错点：

* 把 after-previous 的偏移写进行的 `cond delay`，外层 `par` 仍为 0 → 实际"与上一动画同时"开始。
* 为 each 行都新建一个 `delay="indefinite"` 的点击组 → 每次点击只播一个动画，节奏完全变掉。
* `nodeType` 写对但组结构错（with-previous 行被塞进新的点击组）→ 变成"再点一次"。

`trigger_shape`（"单击某对象时"）用 `interactiveSeq`：

```xml
<p:seq concurrent="1" nextAc="seek">
  <p:cTn id="8" restart="whenNotActive" fill="hold" evtFilter="cancelBubble" nodeType="interactiveSeq">
    <p:stCondLst><p:cond evt="onClick" delay="0"><p:tgtEl><p:spTgt spid="15"/></p:tgtEl></p:cond></p:stCondLst>
    <p:endSync evt="end" delay="0"><p:rtn val="all"/></p:endSync>
    <p:childTnLst>…行…</p:childTnLst>
  </p:cTn>
  <p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst>
</p:seq>
```

`trigger_shape` 蕴含 on-click，行仍是 `clickEffect`，行的 `delay` 变成 TriggerDelayTime。

---

## 5. `presetSubtype` 的编码（**最容易静默播错的地方**）

### 5.1 subtype 是按 presetID 各自定义的编码

源表 `pptx_animation_presets.json` 为**每个 Effect Option 取值**都附了整整一条 PowerPoint-authored
`p:cTn` 行（构建时抽出 132 条 `option_variants`）。因此"选项 → subtype"这件事在多数效果上是**可证的**，
本数据集把它分成四类（`subtype_rule`）：

| `subtype_rule` | 条数 | 含义 | 怎么用 |
|---|---:|---|---|
| `direction_bitmask` | 10 | `direction` 选项，subtype 是 `{1,2,4,8}` 的位和 | 查 `subtype_map`（up/right/down/left）直接算 |
| `other` | 26 | subtype 由枚举选项决定，但不是方向位掩码 | 查 `subtype_by_option` / `option_variants`，**照抄，不要算** |
| `unknown` | 2 | 有 `amount` 参数但源表没有变体行，无法证明 | 只用规范 subtype，不要造变体 |
| `fixed` | 165 | 选项不产生变体行 | 只用规范 subtype |

### 5.2 `direction_bitmask`：位掩码与生成规则

**wipe（已验证，四个方向齐全）**：

```json
{"up": 1, "right": 2, "down": 4, "left": 8}
```

生成规则（选定方向 → 写哪个 subtype，**filter 必须同步**）：

```python
WIPE_SUBTYPE = {"up": 1, "right": 2, "down": 4, "left": 8}
FILTER_BY_DIR = {"up": "wipe(up)", "right": "wipe(right)", "down": "wipe(down)", "left": "wipe(left)"}

def wipe_row(direction, spid):
    p = BY_KEY["entrance_wipe"]
    xml = p["xml_skeleton"]
    xml = xml.replace('presetSubtype="%d"' % p["preset_subtype"],
                      'presetSubtype="%d"' % WIPE_SUBTYPE[direction])
    xml = xml.replace(p["filter"], FILTER_BY_DIR[direction])   # 必须同时改
    return xml.replace("{SPID}", str(spid))
```

**更稳的做法：直接抄 `option_variants`。** 它给的是一条完整的、PowerPoint 亲写的行，
连 `filter` 都是对的——不需要你自己替换两处：

```python
def variant_row(key, option, value, spid):
    p = BY_KEY[key]
    for v in p["option_variants"]:
        if v["option"] == option and v["value"] == value:
            return v["xml_skeleton"].replace("{SPID}", str(spid))
    raise KeyError(f"{key} has no {option}={value} variant")   # 未知即失败
```

10 条 `direction_bitmask` 效果（进入/退出各 5）：

| 效果 | 方向数 | 备注 |
|---|---:|---|
| `entrance_wipe` / `exit_wipe` | 4 | filter 与方向一一对应 |
| `entrance_fly` / `exit_fly` | 8 | 含 4 个斜向；斜向 subtype = 两位之和（`up_left=9=1+8`） |
| `entrance_crawl` / `exit_crawl` | 8 | 同 fly |
| `entrance_strips` / `exit_strips` | 4 | **只有斜向**；基数位由 9/3/6/12 唯一解出（`solved_from_corners`） |
| `entrance_peek` / `exit_peek` | 4 | 见下面的反向陷阱 |

**peek 的反向陷阱**（源表实测）：

| 效果 | `direction=up` 时 | 说明 |
|---|---|---|
| `entrance_peek` | `subtype=1`，`filter="wipe(down)"` | 从上方窥视＝擦除边界**向下**推进，filter 与方向**反向** |
| `exit_peek` | `subtype=1`，`filter="wipe(up)"` | 退出类 filter 与方向**同向** |

两者编号相同、filter 相反——**永远不要用"方向名"去猜 filter**，一律查表。

### 5.3 `other`：有表可查，但不要做算术

26 条 `other` 的 subtype 编码**已知但不可加**，例子：

| 效果 | 选项 → subtype |
|---|---|
| `entrance_blinds` / `exit_blinds` | horizontal=10, vertical=5 |
| `entrance_checkerboard` | horizontal=10, vertical=5 |
| `entrance_box` / `circle` / `diamond` / `plus`（进出各一套） | in=16, out=32 |
| `entrance_split` / `exit_split` | horizontal_in=26, horizontal_out=42, vertical_in=21, vertical_out=37 |
| `entrance_zoom` | in=16, out=32, in_slightly=272, in_center=528, out_slightly=288, out_bottom=36 |
| `exit_zoom` | in=16, out=32, in_slightly=272, in_bottom=20, out_slightly=288, out_center=544 |
| `entrance_faded_zoom` | in=16, in_center=528 |
| `exit_faded_zoom` | out=32, out_center=544 |
| `entrance_wheel` / `exit_wheel` | amount 1/2/3/4/8 → 1/2/3/4/8（数量编码，非方向） |
| `entrance_stretch` / `swivel` / `random_bars` | 混合（含 horizontal/vertical 与 up/right/down/left） |

注意 `entrance_zoom` 与 `exit_zoom` 的**修饰位不同**（`in_bottom` 只在退出侧、`out_bottom` 只在进入侧），
这是"同一 presetID 的 subtype 语义按方向/事件各自定义"的直接证据。

### 5.4 `unknown`（2 条）与警告

`emphasis_spin`、`emphasis_transparency` 的 `amount` 是**数值型**选项，源表没有给对应变体行，
无法证明 subtype 是否随之变化 → 表里只保留规范 subtype，需要改幅度时改**行为属性**
（`p:animRot@by` / `p:prLst`），不要改 subtype。

⚠️ **写错 subtype 不会报错，只会播成别的方向/形态**——这是最典型的静默失败。
Excel/Keynote/LibreOffice 可能直接忽略 subtype 或 filter，所以"本机能播"不等于"方向对"。
校验方式只有一种：写出后回读，把 `presetClass/presetID/presetSubtype` 与表里的三元组比对。

⚠️ **subtype 的编号空间按 presetID 各自定义**：`wipe` 的 4 是"向下"，`fly` 的 4 是"自顶部/自底"，
`box` 的 16 是"向内"，`split` 的 21 是"垂直向内"。**不存在全局方向表**，只能逐条查。

## 6. `bldLst` 与 `p:timing` 的双写规则

`p:timing` 的子元素顺序由 schema 固定：`tnLst` → `bldLst` → `extLst`。
`bldLst` 里每个 `p:bldP@spid` 声明"这个形状要按什么粒度构建"，真正的逐段时序仍在 `tnLst` 里。
两边必须**同时**写，缺一边就是静默失败。

| 场景 | `bldLst` | `tnLst` | 结果 |
|---|---|---|---|
| 整形状动画（本数据集全部 203 条的目标模型） | **不写** | 一条 `par`/行 | 正常；参考件 52 页 `bldLst` 出现 0 次 |
| 文本按段落构建 | `<p:bldP spid="12" grpId="0" build="p" bldLvl="1"/>` | 行内加 `<p:iterate type="lt"><p:tmAbs val="…"/></p:iterate>` 或 `p:tmPct` | 逐段出现 |
| 只写 `bldP` 不写 `iterate` | 有 | 无 | **静默**：PowerPoint 一次全部出现，`bldP` 形同注释 |
| 只写 `iterate` 不写 `bldP` | 无 | 有 | 播成一次整体，或按首个段落构建，行为不确定 |

硬规则（来自本仓库上游 `pptx-animations.md` §5，与参考件一致）：

1. **`p:bldP@spid` 只能指向有文本的 `p:sp`。** 指向 `p:grpSp` 或 `p:pic` 会生成非法构建引用，
   PowerPoint 打开时提示"需要修复"。本 skill 的目标是顶层组合/图片，所以**不写 `bldLst`**。
2. 需要"标题先出、正文逐条"时，用**多个形状 + 多条 timing 行**（每条一个 `p:spTgt`），
   不要用 `bldP` 去切一个形状里的段落。
3. 若必须保留源文件里已有的 `bldLst`（编辑既有 deck）：**原样保留**，不要按新行重排；
   校验时把它当作"源文件事实"，只检查 `spid` 仍存在。
4. `p:bldP` 的属性（`build`/`bldLvl`/`animBg`/`rev`/`advAuto`）与 `tnLst` 的 `p:iterate`（`type`/`tmAbs`/`tmPct`）
   是**两套**表达，改一处必须改另一处。

---

## 7. 整页切换怎么写（`transitions.json`）

### 7.1 ISO 效果：一个 `p:transition`

```xml
<p:transition spd="med"><p:fade/></p:transition>
<p:transition spd="med"><p:wipe dir="r"/></p:transition>
<p:transition spd="med"><p:split orient="horz" dir="out"/></p:transition>
```

可用元素只有 21 个（`pml.xsd` 的 `CT_SlideTransition` 选择项）：
`blinds checker circle dissolve comb cover cut diamond fade newsflash plus pull push random randomBar split strips wedge wheel wipe zoom`。
48 个画廊键里只有 **16 个**直接用 ISO 元素；`shape` 通过 Effect Options 还能产出 `diamond`/`plus`，
`clock` 的 `style=wedge` 产出 `wedge` → 共 **19/21** 可达，唯二不可达的是 `strips` 与 `newsflash`
（旧短名 `strips`/`newsflash` 分别归一化到 `wipe`/`p14:flash`）。

### 7.2 扩展效果：必须 `mc:AlternateContent`

```xml
<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">
  <mc:Choice xmlns:p159="http://schemas.microsoft.com/office/powerpoint/2015/09/main" Requires="p159">
    <p:transition xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" spd="med">
      <p159:morph option="byObject"/>
    </p:transition>
  </mc:Choice>
  <mc:Fallback>
    <p:transition xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" spd="med">
      <p:fade/>
    </p:transition>
  </mc:Fallback>
</mc:AlternateContent>
```

与参考件逐项比对（`transitions.json → morph → deck_conformance`，全部 true）：

| 项 | 参考件 | 本表骨架 |
|---|---|---|
| 包裹 | `mc:AlternateContent` → `mc:Choice[Requires="p159"]` | 同 |
| 元素 | `p159:morph` | 同 |
| 属性 | `option="byObject"`（**不是** `morph_by`） | 同 |
| 兜底 | `mc:Fallback` → `p:transition` → `p:fade` | 同 |
| 速度 | `spd="med"` | 同 |

`morph_by` 是**授权层**选项名（值 `object`/`word`/`character`），落盘是 `option`（值 `byObject`/`byWord`/`byChar`），
见 `option_encoding.morph_by.wire_name="option"`。写错属性名 PowerPoint 会忽略整条切换。

**`option_encoding` 里的 `null` = 省略该属性、走 schema 默认值**，不是"没有方向"：

| 元素 | 属性 | pml.xsd 默认 |
|---|---|---|
| `p:push` / `p:wipe` | `dir` | `l`（所以"向左"表现为不写 `dir`） |
| `p:cover` / `p:pull` | `dir` | `lu` |
| `p:zoom`（含 `box`） | `dir` | `out` |
| `p:blinds` / `p:checker` / `p:comb` / `p:randomBar` | `dir` | `horz` |
| `p:split` | `orient` / `dir` | `horz` / `out` |

### 7.3 时长：`p14:dur`

PowerPoint 把切换时长写成 `p:transition` 上的**扩展属性** `p14:dur`（毫秒），并在同一元素上就地声明 `xmlns:p14`：

```xml
<p:transition spd="med" xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" p14:dur="700">
  <p159:morph option="byObject"/>
</p:transition>
```

参考件 `slide21.xml` 实测 `p14:dur="700"`；其余 51 页只有 `spd="med"`。
`default_duration`（0.4s）是**生成器默认**，不是 PowerPoint 的每效果默认值——不要把它当成"官方默认时长"。
`spd` 与 `p14:dur` 同时存在时，现代 PowerPoint 以 `p14:dur` 为准；`spd` 只是给旧客户端的提示。

### 7.4 顺序与位置

`p:transition`（或它的 `mc:AlternateContent`）必须在 `p:clrMapOvr` 之后、`p:timing` 之前；
写 `advTm` 时还要把 `ppt/presProps.xml` 的 `p:presentationPr/p:showPr@useTimings` 置 1。
`p:extLst` 永远最后。

---

## 8. 静默失败排查清单

按"症状 → 先查什么"排列。**PowerPoint 不报错 ≠ 写对了。**

1. **完全没动画，但 XML 有 `p:timing`**
   → `p:timing` 是否在 `p:clrMapOvr` 之后（放在 `p:cSld` 前会被忽略）；`tnLst` 根是否是 `par` 包 `tmRoot`；
   `p:seq` 是否缺 `prevCondLst`/`nextCondLst`。
2. **点了没反应**
   → `nodeType` 是否写成了 `afterEffect`（模板原样值）；点击组的 `cond delay` 是否是 `indefinite`。
3. **一次点击播完全部**
   → 所有行挤在同一个 `delay="0"` 段里；after-previous 的偏移没写到外层 `par`。
4. **动画对象错位/不动**
   → `p:spTgt@spid` 指向了不存在的形状（尤其复制形状后没更新 id）；`p:cNvPr@id` 与 `spid` 必须一致。
5. **方向不对（最常见）**
   → `presetSubtype` 与 `filter` 是否**同时**改（§5）；subtype 是否套用了别的 presetID 的编号。
6. **PowerPoint 打开提示"需要修复"**
   → `p:cTn@id` 重复；`presetClass` 与 key 不符（如把 `exit_*` 写成 `entr`）；`p:bldP` 指向组合/图片；
   MCE 的 `Requires` 前缀没有声明。
7. **媒体页被误判成未知动画**
   → `presetClass="mediacall"`（presetID 1=play、2=togglePause，包 `p:cmd`）与 `presetClass="verb"`
   是**按设计**不在 203 条表内的，识别后跳过；参考件 14 个 mediacall 节点即属此类。
8. **切换不生效 / 老版本白屏**
   → 扩展效果是否漏了 `mc:AlternateContent`；`mc:Fallback` 里是否给了 `p:fade`；
   `Requires` 前缀是否在 `Choice`（或祖先）上声明；`p:transition` 是否写在了 `p:timing` 之后。
9. **morph 变成普通淡入**
   → 属性名写成 `morph_by="object"`（应为 `option="byObject"`）；或 `p159` 前缀未声明。
10. **时长不生效**
    → 时长要写在 `p14:dur`（毫秒），不是 `dur`；`p:cTn@dur` 是**行为内部**时长，两者不同。
11. **回读不一致**
    → 用 `verify_vocab.py` 的同款断言：三元组、`spid`、`id` 唯一性、行为树标签集合、`filter`。
    上游 `pptx_animations.py` 的读回校验也直接比对这五项。

---

## 9. 待证清单（本机素材无法确证，**不要猜**）

### 9.1 `subtype_rule="unknown"`（仅 2 条）

| key | 缺什么 |
|---|---|
| `emphasis_spin` | `amount` 是数值型旋转角度，源表没有变体行，无法证明 subtype 是否随角度变化 |
| `emphasis_transparency` | 同上，`amount` 为透明度数值 |

其余 39 条早期被判为 unknown 的效果，已在源表里找到逐选项的 PowerPoint-authored 变体行，
分别升级为 `direction_bitmask`（10 条）与 `other`（26 条），映射见 `subtype_by_option`。
**不再有"方向未知"的静默猜测项。**

### 9.2 `name_zh = null`（45 条）

`entrance_crawl`、`entrance_color_reveal`、`entrance_ease_in`、`entrance_swish`、`entrance_thin_line`、
`entrance_whip`、`entrance_ascend`、`emphasis_brush_on_color`、`emphasis_brush_on_underline`、
`emphasis_color_blend`、`emphasis_color_wave`、`emphasis_complementary_color`、`emphasis_complementary_color2`、
`emphasis_contrasting_color`、`emphasis_desaturate`、`emphasis_grow_with_color`、`emphasis_style_emphasis`、
`emphasis_vertical_grow`、`emphasis_shimmer`、`emphasis_3d_turntable`、`emphasis_3d_swing`、
`emphasis_3d_jump_and_turn`、`path_pointy_star`、`path_curved_square`、`path_curved_x`、
`path_vertical_figure8`、`path_curvy_star`、`path_loopde_loop`、`path_horizontal_figure8`、`path_peanut`、
`path_figure8_four`、`path_neutron`、`path_swoosh`、`path_inverted_square`、`path_s_curve1`、`path_s_curve2`、
`path_curvy_left`、`path_curvy_right`、`exit_crawl`、`exit_color_reveal`、`exit_ease_in`、`exit_swish`、
`exit_thin_line`、`exit_whip`、`exit_ascend`

原因：本机 PowerPoint 中文资源（`2052/PPINTL.DLL`）为打包格式，`LoadStringW` 取不到；
没有第二份可机读的中文名来源，**宁可留 null 也不编**。显示时回退到 `name_en`。

### 9.3 其它"不完全确定"

| 项 | 状态 |
|---|---|
| `entrance_fly` 的斜向 subtype | 已由源表变体行确证（9/3/6/12），但斜向的**视觉语义**（哪个角起始）未逐一回放验证 |
| `emphasis_spin` / `emphasis_transparency` 的 subtype | 无法证明是否随 `amount` 变化（`unknown`） |
| `observable` 全部字段 | `inferred`：是对行为树的解释，不是 PowerPoint 存的字符串 |
| `name_zh` 全部字段 | `inferred`（见 §1.4） |
| 切换 `default_duration=0.4` | 生成器默认，非 PowerPoint 每效果默认 |
| `p:spd` 与 `p14:dur` 同时存在时的优先级 | 参考件只有单侧证据（`slide21` 的 700ms），未做双写实验 |

---

## 10. 参考件实测指纹（用于回归）

解包目录：`D:\Work\CUPT\.recon\pt\ppt\slides\`（52 个 `slideN.xml`）。

| 事实 | 数值 |
|---|---|
| 页数 | 52 |
| 使用 `p159:morph` 的页 | 52/52（全部走 `mc:AlternateContent` + `p:fade` 兜底） |
| 有 `p:timing` 的页 | 16 |
| 有对象动画（`entr`/`exit`/`emph`/`path`）的页 | 14 |
| 只有媒体命令（`mediacall`）的页 | 2（`slide10`、`slide11`） |
| `bldLst` 出现次数 | 0 |
| 对象动画三元组（8 种） | `entr/10/0`×36、`entr/22/4`×6、`entr/1/0`×5、`entr/22/1`×3、`entr/2/2`×3、`entr/22/2`×2、`entr/2/4`×2、`entr/22/8`×1 |
| fallback `filter` | `fade`、`wipe(down|up|right|left)` |
| 媒体节点 | `mediacall/1/0`×7（play）、`mediacall/2/0`×7（pause） |
| `p:spd` | `med`×101，另有 1 处 `p14:dur="700"`（`slide21`） |
| slide 子元素顺序 | `cSld, clrMapOvr, AlternateContent[, timing]` |

这 8 个三元组里，`entr/22/1|2|8` 与 `entr/2/2` **不在** 203 条规范表里（表只记规范默认 subtype），
它们是 `subtype_variants` 的来源——校验器会把它们判为"已解释"，其它未知三元组一律失败。

---

## 11. 校验与再生成

```bash
cd D:\Work\CUPT
python skills/acadeck/scripts/build_vocab.py            # 重新生成三份 JSON（幂等）
python skills/acadeck/scripts/build_vocab.py --check    # 与源码比对，0 = 一致
python skills/acadeck/scripts/build_vocab.py --print-counts
python skills/acadeck/scripts/verify_vocab.py           # 75 项自洽 + schema 校验
python skills/acadeck/scripts/verify_vocab.py --pml-xsd /tmp/pml.xsd
```

* `build_vocab.py` 只从 `--ppt-master`（默认 `C:\Users\ernes\.dsh\skills\ppt-master\scripts`）读表；
  换机器时传 `--ppt-master`。`--deck` 指向解包后的参考件，缺失时降级为 `deck: null`（不失败）。
* `verify_vocab.py` 会自动找 `pml.xsd`（`--pml-xsd`、`$ACADECK_PML_XSD`、`references/pml.xsd`、临时目录）；
  找不到时 schema 相关三项标 FAIL 并说明原因，其余检查照常。
* 官方 schema 获取地址（本机副本来自这里，构建时记录 sha256）：
  `https://raw.githubusercontent.com/anthropics/skills/main/skills/pptx/scripts/office/schemas/ISO-IEC29500-4_2016/pml.xsd`
* 修改中文名 / `observable` / filter 语义 → 改 `build_vocab.py` 顶部的 `_ZH_PRESET` / `_OBSERVABLE_EXTRA` /
  `_FILTER_SEMANTICS`，再跑 `build_vocab.py`；**不要手改 JSON**（`--check` 会立刻报 DRIFT）。
