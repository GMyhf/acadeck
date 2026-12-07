#!/usr/bin/env python
"""Build the curated icon set used by acadeck slides.

Why a curated set instead of "the whole Font Awesome"
----------------------------------------------------
1. Emoji are banned (they render differently per machine and read as amateur).
2. Searching 1,895 icons at generation time wastes the agent's context.
3. Slides need consistency: one style (``solid``) and one stroke weight.

So this script keeps a **short, discipline-relevant list** with Chinese labels
and search tags, and emits real ``.svg`` files plus a searchable index.

Source of truth: Font Awesome Free 6.x ``metadata/icons.json``
(``https://raw.githubusercontent.com/FortAwesome/Font-Awesome/6.x/metadata/icons.json``).
License: icons CC BY 4.0, fonts SIL OFL 1.1, code MIT —
see https://fontawesome.com/license/free. Attribution is written into the
generated ``LICENSE.md`` and must survive into any distributed deck.

Usage
-----
    python build_icons.py --metadata fa_icons.json --out ../assets/icons
    python build_icons.py --metadata fa_icons.json --check

Exit codes: 0 ok, 1 missing/unfree icon or check failure, 2 bad input.
"""
from __future__ import annotations

import argparse
import hashlib
import json
import sys
from pathlib import Path

# (fa_name, 中文名, [检索标签], 使用建议)
# Rule of thumb for advice: an icon may punctuate, never carry the only meaning.
CURATED: list[tuple[str, str, list[str], str]] = [
    # --- 物理与实验 -------------------------------------------------------
    ("atom", "原子", ["原子", "物理", "微观", "量子"], "章节视觉锚；不单独代表概念"),
    ("magnet", "磁铁", ["磁", "磁场", "磁性", "实验"], "磁性实验章节锚"),
    ("flask", "烧瓶", ["化学", "实验", "溶液"], "实验章节锚"),
    ("vial", "试管", ["试管", "样品", "实验"], "样品/试剂"),
    ("microscope", "显微镜", ["显微", "观测", "小尺度"], "观测手段章节"),
    ("thermometer", "温度计", ["温度", "热学", "测量"], "热学测量"),
    ("temperature-half", "半温", ["温度", "半导", "热"], "温度区间标记"),
    ("bolt", "闪电", ["电", "闪电", "高压", "瞬态"], "电学/瞬态"),
    ("wave-square", "方波", ["波形", "信号", "方波", "振动"], "信号与振动"),
    ("water", "水", ["水", "流体", "液面"], "流体实验"),
    ("wind", "风", ["气流", "风", "流动"], "气流/流场"),
    ("fire", "火", ["燃烧", "热", "火焰"], "燃烧类题目"),
    ("snowflake", "雪花", ["低温", "结晶", "冰"], "低温/结晶"),
    ("radiation", "辐射", ["辐射", "核", "放射性"], "辐射类题目"),
    ("gauge", "仪表", ["仪表", "读数", "压力"], "读数/压力"),
    ("gauge-high", "高读数", ["仪表", "高速", "满载"], "高值标记"),
    ("scale-balanced", "天平", ["天平", "称量", "平衡"], "称量/平衡"),
    ("weight-hanging", "砝码", ["砝码", "质量", "重力"], "质量/配重"),
    ("ruler", "直尺", ["尺度", "长度", "测量"], "长度测量"),
    ("syringe", "注射器", ["注入", "流量", "控制"], "注入/流量控制"),
    ("circle-nodes", "节点网络", ["网络", "模型", "关联"], "模型关系"),
    ("satellite", "卫星", ["轨道", "航天"], "轨道类题目"),
    ("rocket", "火箭", ["推进", "发射"], "推进类题目"),
    ("compass-drafting", "圆规", ["作图", "几何", "构造"], "几何构造"),
    # --- 数据与图表 -------------------------------------------------------
    ("chart-line", "折线图", ["折线", "趋势", "数据"], "指代某个图时作行首装饰"),
    ("chart-bar", "柱状图", ["柱状", "对比", "数据"], "对比类"),
    ("chart-area", "面积图", ["面积", "累积", "数据"], "累积量"),
    ("chart-pie", "饼图", ["占比", "比例"], "占比（少用）"),
    ("chart-simple", "简图", ["图表", "数据"], "通用图表"),
    ("table", "表格", ["表格", "数据", "行列"], "表格页"),
    ("calculator", "计算器", ["计算", "数值", "求解"], "数值求解"),
    ("percent", "百分比", ["百分比", "比例", "提升"], "相对变化"),
    ("infinity", "无穷", ["无穷", "极限", "极限值"], "极限/发散"),
    ("square-root-variable", "根式", ["根号", "开方", "公式"], "公式页锚"),
    ("equals", "等于", ["等于", "等式", "关系"], "等式关系"),
    ("not-equal", "不等", ["不等", "差异"], "差异标记"),
    ("divide", "除", ["除法", "比值"], "比值"),
    ("superscript", "上标", ["上标", "指数", "幂"], "幂次"),
    ("subscript", "下标", ["下标", "索引", "分量"], "分量"),
    ("plus", "加", ["加", "增加", "正"], "增量"),
    ("minus", "减", ["减", "减少", "负"], "减量"),
    # --- 方向与流程 -------------------------------------------------------
    ("arrow-right", "右箭头", ["向右", "流程", "后续"], "流程推进"),
    ("arrow-left", "左箭头", ["向左", "回退"], "回退"),
    ("arrow-up", "上箭头", ["向上", "升高"], "升高"),
    ("arrow-down", "下箭头", ["向下", "降低"], "降低"),
    ("arrow-right-long", "长右箭头", ["长箭头", "推进"], "跨区推进"),
    ("arrow-trend-up", "上升趋势", ["上升", "增长"], "增长趋势"),
    ("arrow-trend-down", "下降趋势", ["下降", "衰减"], "衰减趋势"),
    ("arrows-left-right", "左右互换", ["互换", "转换", "可逆"], "可逆过程"),
    ("arrows-up-down", "上下调整", ["调整", "范围"], "范围标记"),
    ("arrows-rotate", "循环", ["循环", "迭代", "反馈"], "迭代/反馈"),
    ("arrow-turn-down", "转折向下", ["转折", "分支"], "分支流程"),
    ("rotate", "旋转", ["旋转", "转动", "角速度"], "转动"),
    ("rotate-right", "顺时针", ["顺时针", "转向"], "转向"),
    ("repeat", "重复", ["重复", "周期"], "周期"),
    ("diagram-project", "项目图", ["结构", "框架", "分解"], "结构分解"),
    ("diagram-successor", "后继图", ["流程", "后继", "步骤"], "步骤链"),
    ("sitemap", "层级图", ["层级", "结构", "组织"], "层级结构"),
    ("timeline", "时间线", ["时间线", "历程", "阶段"], "时间轴"),
    ("list-ol", "有序列表", ["列表", "编号", "步骤"], "步骤编号"),
    ("list-check", "清单", ["清单", "检查", "要点"], "核查清单"),
    # --- 强调与状态 -------------------------------------------------------
    ("circle-exclamation", "感叹", ["注意", "警告", "要点"], "⚠ 必须配文字，不单独用"),
    ("triangle-exclamation", "三角警告", ["警告", "风险", "异常"], "⚠ 必须配文字"),
    ("circle-check", "对勾", ["正确", "通过", "确认"], "必须配文字（色盲不辨红绿）"),
    ("circle-xmark", "叉", ["错误", "失败", "排除"], "必须配文字"),
    ("circle-info", "信息", ["说明", "注释", "定义"], "注释"),
    ("circle-question", "疑问", ["问题", "待解", "提问"], "待解决问题"),
    ("lightbulb", "灯泡", ["思路", "假设", "洞见"], "假设/洞见（每份 ≤1 次）"),
    ("star", "星", ["重点", "亮点", "评分"], "慎用，易显张扬"),
    ("flag", "旗", ["目标", "里程碑"], "里程碑"),
    ("bullseye", "靶心", ["目标", "聚焦", "命中"], "聚焦点"),
    ("crosshairs", "准星", ["定位", "瞄准", "精确"], "定位"),
    ("magnifying-glass", "放大镜", ["放大", "查找", "细节"], "细节放大"),
    # --- 学术与文档 -------------------------------------------------------
    ("book", "书", ["文献", "参考", "理论"], "文献引用"),
    ("book-open", "打开的书", ["阅读", "综述", "文献"], "综述"),
    ("file-lines", "文档", ["文档", "论文", "报告"], "论文"),
    ("graduation-cap", "学位帽", ["学术", "学校", "教育"], "学术场合"),
    ("building-columns", "机构建筑", ["机构", "学校", "单位"], "单位标识（university 非免费款，用此替代）"),
    ("pen", "笔", ["写作", "记录", "修改"], "记录"),
    ("pen-nib", "笔尖", ["撰写", "标注"], "标注"),
    ("quote-left", "引号", ["引用", "原文", "引述"], "引用原文"),
    ("fingerprint", "指纹", ["特征", "标识", "唯一"], "特征标识"),
    ("code", "代码", ["代码", "程序", "仿真"], "数值仿真"),
    ("gear", "齿轮", ["参数", "设置", "机制"], "参数/机制"),
    ("cubes", "立方堆", ["结构", "晶体", "多体"], "晶体/多体"),
    ("layer-group", "图层", ["分层", "多层", "叠加"], "分层结构"),
    ("object-group", "组合", ["组合", "分组", "整体"], "分组"),
    ("shapes", "形状", ["形状", "几何", "构造"], "几何"),
    ("vector-square", "矢量框", ["矢量", "边界", "域"], "边界/域"),
    ("bezier-curve", "贝塞尔", ["曲线", "拟合", "插值"], "拟合曲线"),
    ("cube", "立方体", ["三维", "立体", "体元"], "三维示意"),
    ("draw-polygon", "多边形", ["多边形", "区域"], "区域"),
    ("object-ungroup", "解组", ["拆分", "分解"], "分解"),
]


def load_metadata(path: Path) -> dict:
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except FileNotFoundError:
        raise SystemExit(f"ERROR: metadata not found: {path}")
    except json.JSONDecodeError as exc:
        raise SystemExit(f"ERROR: metadata is not JSON: {exc}")


def resolve(meta: dict, name: str) -> dict | None:
    """Return the solid-style record for *name*, or None if unusable."""
    rec = meta.get(name)
    if rec is None:
        return None
    if "solid" not in (rec.get("free") or []):
        return None
    svg = rec.get("svg") or {}
    if "solid" not in svg:
        return None
    return rec


def build(meta: dict, out: Path, verbose: bool) -> tuple[int, list[str]]:
    missing: list[str] = []
    icons: list[dict] = []
    out.mkdir(parents=True, exist_ok=True)

    for name, name_zh, tags, advice in CURATED:
        rec = resolve(meta, name)
        if rec is None:
            missing.append(name)
            continue
        raw = rec["svg"]["solid"]["raw"]
        view_box = rec["svg"]["solid"].get("viewBox", "0 0 512 512")
        svg_path = out / f"{name}.svg"
        svg_path.write_text(raw.rstrip() + "\n", encoding="utf-8")
        icons.append({
            "name": name,
            "name_zh": name_zh,
            "tags_zh": tags,
            "label": rec.get("label", name),
            "unicode": rec.get("unicode"),
            "style": "solid",
            "viewBox": view_box,
            "file": f"{name}.svg",
            "sha256": hashlib.sha256(raw.encode("utf-8")).hexdigest()[:16],
            "advice_zh": advice,
        })
        if verbose:
            print(f"  ok   {name:22s} {name_zh}")

    index = {
        "schema_version": 1,
        "source": "Font Awesome Free 6.x, style=solid",
        "source_url": "https://raw.githubusercontent.com/FortAwesome/Font-Awesome/6.x/metadata/icons.json",
        "license": {
            "icons": "CC BY 4.0",
            "fonts": "SIL OFL 1.1",
            "code": "MIT",
            "url": "https://fontawesome.com/license/free",
            "obligation": "分发含图标的 deck 时须保留署名（见 LICENSE.md）",
        },
        "usage_policy": {
            "banned": "禁止 Unicode emoji 充当图标",
            "may": "图标可作行首装饰或章节视觉锚，每页 ≤1 个",
            "may_not": "图标不得单独承担信息（不得用图标替代文字标签）",
            "insert_as": "SVG 作为矢量图插入；需要改色时在 PowerPoint 里「转换为形状」",
        },
        "count": len(icons),
        "icons": icons,
    }
    (out / "index.json").write_text(
        json.dumps(index, ensure_ascii=False, indent=2), encoding="utf-8")

    (out / "LICENSE.md").write_text(
        "# 图标许可\n\n"
        "本目录的 SVG 取自 **Font Awesome Free 6.x**（style = solid）。\n\n"
        "| 资产 | 许可 |\n|---|---|\n"
        "| 图标 | CC BY 4.0 |\n| 字体 | SIL OFL 1.1 |\n| 代码 | MIT |\n\n"
        "许可全文：https://fontawesome.com/license/free\n\n"
        "**义务**：任何包含这些图标的对外分发材料，须保留如下署名：\n\n"
        "> Icons by Font Awesome Free (https://fontawesome.com), CC BY 4.0.\n\n"
        "**不需要**署名的场合：仅内部使用、不作为公开材料交付。\n",
        encoding="utf-8")

    return len(icons), missing


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description="Build the acadeck curated icon set.")
    ap.add_argument("--metadata", required=True, help="Font Awesome metadata/icons.json")
    ap.add_argument("--out", default=None, help="output dir (default: ../assets/icons)")
    ap.add_argument("--check", action="store_true",
                    help="verify only; write nothing")
    ap.add_argument("--quiet", action="store_true")
    args = ap.parse_args(argv)

    meta = load_metadata(Path(args.metadata))
    out = Path(args.out) if args.out else Path(__file__).resolve().parent.parent / "assets" / "icons"

    if args.check:
        missing = [n for n, *_ in CURATED if resolve(meta, n) is None]
        for name in missing:
            print(f"MISSING/UNFREE: {name}")
        print(f"\n{len(CURATED) - len(missing)}/{len(CURATED)} curated icons are free+solid")
        return 1 if missing else 0

    count, missing = build(meta, out, verbose=not args.quiet)
    for name in missing:
        print(f"SKIP (not free/solid): {name}")
    print(f"\n{count} icons written to {out}")
    print(f"index: {out / 'index.json'}")
    return 0 if not missing else 1


if __name__ == "__main__":
    raise SystemExit(main())
