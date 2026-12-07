#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""Rebuild the acadeck OOXML animation vocabulary data set.

The three data files under ``skills/acadeck/data/`` are *generated* from the
PowerPoint-authored tables shipped with the ``ppt-master`` skill:

  * ``pptx_animation_presets.json`` + ``pptx_animations.py``  -> 203 object presets
  * ``pptx_transitions.py``                                   -> 48 slide transitions

Nothing in this script invents a triple.  Every ``preset_id`` /
``preset_subtype`` / ``preset_class`` / transition element/attribute comes out
of those two sources, and every generated row is re-parsed before it is
written.  Hand-written annotation (Chinese UI names, one-line ``observable``
text, filter semantics) lives in the ``_ZH_*`` / ``_OBSERVABLE_EXTRA`` /
``_FILTER_SEMANTICS`` tables near the top of this file, i.e. it is versioned
together with the generator instead of being edited inside the JSON.

Usage
-----
    python build_vocab.py                 # regenerate the three JSON files
    python build_vocab.py --check         # verify the JSON files match the source
    python build_vocab.py --check --quiet # exit code only (0 = in sync)
    python build_vocab.py --print-counts  # report counts and exit

``--check`` rebuilds every document in memory from the current ppt-master
source and compares it with the file on disk.  Exit code 0 means "the tables
are still exactly what the source produces"; 1 means drift or a broken source.
"""

from __future__ import annotations

import argparse
import hashlib
import importlib.util
import json
import os
import re
import sys
import xml.etree.ElementTree as ET
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Sequence, Tuple

# --------------------------------------------------------------------------
# paths
# --------------------------------------------------------------------------

SKILL_ROOT = Path(__file__).resolve().parents[1]           # skills/acadeck
DATA_DIR = SKILL_ROOT / "data"
DEFAULT_PPT_MASTER = Path(r"C:\Users\ernes\.dsh\skills\ppt-master\scripts")
DEFAULT_DECK = Path(r"D:\Work\CUPT\.recon\pt\ppt\slides")

PML_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
P14_NS = "http://schemas.microsoft.com/office/powerpoint/2010/main"
P15_NS = "http://schemas.microsoft.com/office/powerpoint/2012/main"
P159_NS = "http://schemas.microsoft.com/office/powerpoint/2015/09/main"
MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"

NS_BY_PREFIX = {"p": PML_NS, "p14": P14_NS, "p15": P15_NS, "p159": P159_NS, "mc": MC_NS}
PREFIX_BY_NS = {v: k for k, v in NS_BY_PREFIX.items()}

# 21 transition children of CT_SlideTransition (ISO/IEC 29500-4:2016 pml.xsd).
# verify_vocab.py and --pml-xsd re-derive this list from the schema and fail on
# drift, so this constant is a checked copy, not a remembered one.
ISO_TRANSITION_ELEMENTS = (
    "blinds", "checker", "circle", "dissolve", "comb", "cover", "cut", "diamond",
    "fade", "newsflash", "plus", "pull", "push", "random", "randomBar", "split",
    "strips", "wedge", "wheel", "wipe", "zoom",
)

CLASS_ORDER = ("entr", "emph", "path", "exit")
CLASS_BY_CATEGORY = {
    "entrance": "entr",
    "emphasis": "emph",
    "path": "path",
    "exit": "exit",
}
CATEGORY_BY_CLASS = {v: k for k, v in CLASS_BY_CATEGORY.items()}
KEY_PREFIX_BY_CLASS = {"entr": "entrance_", "emph": "emphasis_", "exit": "exit_", "path": "path_"}
CLASS_ZH = {"entr": "进入", "emph": "强调", "exit": "退出", "path": "动作路径"}

# --------------------------------------------------------------------------
# curated annotation: PowerPoint zh-CN UI names
# --------------------------------------------------------------------------
# These strings are *not* machine-readable anywhere on this machine: the zh-CN
# PowerPoint resources (root/Office16/2052/PPINTL.DLL) ship as a packed blob
# (LoadStringW returns 0 for every id), so the only honest provenance is "UI
# knowledge".  Every non-null value therefore carries
# name_zh_confidence="inferred" in the output; names that could not be pinned
# down are left null instead of being guessed.
#
# Keys not present here -> name_zh = null.
_ZH_PRESET: Dict[str, str] = {
    # ---- entrance: standard gallery (PowerPoint 2007+ zh-CN) ----
    "entrance_appear": "出现",
    "entrance_fly": "飞入",
    "entrance_blinds": "百叶窗",
    "entrance_box": "盒状",
    "entrance_checkerboard": "棋盘",
    "entrance_circle": "圆形",
    "entrance_diamond": "菱形",
    "entrance_dissolve": "溶解",
    "entrance_fade": "淡出",
    "entrance_flash_once": "闪烁一次",
    "entrance_peek": "窥视",
    "entrance_plus": "十字形",
    "entrance_random_bars": "随机线条",
    "entrance_split": "分割",
    "entrance_stretch": "伸展",
    "entrance_strips": "条带",
    "entrance_swivel": "空翻",
    "entrance_wedge": "楔入",
    "entrance_wheel": "轮子",
    "entrance_wipe": "擦除",
    "entrance_zoom": "缩放",
    "entrance_random_effects": "随机效果",
    # ---- entrance: Office 2010+ gallery ----
    "entrance_boomerang": "回旋",
    "entrance_bounce": "弹跳",
    "entrance_credits": "字幕式",
    "entrance_float": "漂浮",
    "entrance_grow_and_turn": "增长并旋转",
    "entrance_light_speed": "光速",
    "entrance_pinwheel": "风车",
    "entrance_rise_up": "上升",
    "entrance_unfold": "展开",
    "entrance_center_revolve": "中心旋转",
    "entrance_faded_swivel": "淡出式空翻",
    "entrance_descend": "下降",
    "entrance_sling": "甩出",
    "entrance_spinner": "纺车",
    "entrance_stretchy": "弹性",
    "entrance_zip": "拉链",
    "entrance_arc_up": "弧形上升",
    "entrance_faded_zoom": "淡出式缩放",
    "entrance_glide": "滑动",
    "entrance_expand": "扩展",
    "entrance_flip": "翻转",
    "entrance_fold": "折叠",
    "entrance_3d_arrive": "3D 到达",
    "entrance_spiral": "螺旋",
    # ---- emphasis ----
    "emphasis_change_fill_color": "更改填充颜色",
    "emphasis_change_font": "更改字体",
    "emphasis_change_font_color": "更改字体颜色",
    "emphasis_change_font_size": "更改字号",
    "emphasis_change_font_style": "更改字体样式",
    "emphasis_grow_shrink": "放大/缩小",
    "emphasis_change_line_color": "更改线条颜色",
    "emphasis_spin": "旋转",
    "emphasis_transparency": "透明度",
    "emphasis_bold_flash": "加粗闪烁",
    "emphasis_bold_reveal": "加粗显示",
    "emphasis_darken": "变暗",
    "emphasis_lighten": "变亮",
    "emphasis_flicker": "闪烁",
    "emphasis_teeter": "跷跷板",
    "emphasis_wave": "波浪",
    "emphasis_blast": "爆炸",
    "emphasis_flash_bulb": "闪光灯",
    # ---- exit: same gallery names, event = leave ----
    "exit_appear": "消失",
    "exit_fly": "飞出",
    "exit_blinds": "百叶窗",
    "exit_box": "盒状",
    "exit_checkerboard": "棋盘",
    "exit_circle": "圆形",
    "exit_diamond": "菱形",
    "exit_dissolve": "溶解",
    "exit_fade": "淡出",
    "exit_flash_once": "闪烁一次",
    "exit_peek": "窥视",
    "exit_plus": "十字形",
    "exit_random_bars": "随机线条",
    "exit_split": "分割",
    "exit_stretch": "伸展",
    "exit_strips": "条带",
    "exit_swivel": "空翻",
    "exit_wedge": "楔入",
    "exit_wheel": "轮子",
    "exit_wipe": "擦除",
    "exit_zoom": "缩放",
    "exit_random_effects": "随机效果",
    "exit_boomerang": "回旋",
    "exit_bounce": "弹跳",
    "exit_credits": "字幕式",
    "exit_float": "漂浮",
    "exit_grow_and_turn": "增长并旋转",
    "exit_light_speed": "光速",
    "exit_pinwheel": "风车",
    "exit_rise_up": "上升",
    "exit_unfold": "展开",
    "exit_center_revolve": "中心旋转",
    "exit_faded_swivel": "淡出式空翻",
    "exit_descend": "下降",
    "exit_sling": "甩出",
    "exit_spinner": "纺车",
    "exit_stretchy": "弹性",
    "exit_zip": "拉链",
    "exit_arc_up": "弧形上升",
    "exit_faded_zoom": "淡出式缩放",
    "exit_glide": "滑动",
    "exit_expand": "扩展",
    "exit_flip": "翻转",
    "exit_fold": "折叠",
    "exit_3d_arrive": "3D 到达",
    "exit_spiral": "螺旋",
    # ---- motion paths: PowerPoint zh-CN path gallery / geometric name ----
    "path_circle": "圆形",
    "path_right_triangle": "直角三角形",
    "path_diamond": "菱形",
    "path_hexagon": "六边形",
    "path_5_point_star": "五角星",
    "path_crescent_moon": "新月形",
    "path_square": "正方形",
    "path_trapezoid": "梯形",
    "path_heart": "心形",
    "path_octagon": "八边形",
    "path_6_point_star": "六角星",
    "path_football": "橄榄球",
    "path_equal_triangle": "等边三角形",
    "path_parallelogram": "平行四边形",
    "path_pentagon": "五边形",
    "path_4_point_star": "四角星",
    "path_8_point_star": "八角星",
    "path_teardrop": "水滴形",
    "path_bean": "豆形",
    "path_plus": "加号",
    "path_inverted_triangle": "倒三角形",
    "path_left": "向左",
    "path_right": "向右",
    "path_up": "向上",
    "path_down": "向下",
    "path_diagonal_up_right": "向右上对角线",
    "path_diagonal_down_right": "向右下对角线",
    "path_arc_up": "向上弧",
    "path_arc_down": "向下弧",
    "path_arc_left": "向左弧",
    "path_arc_right": "向右弧",
    "path_turn_up": "向上转弯",
    "path_turn_down": "向下转弯",
    "path_turn_right": "向右转弯",
    "path_turn_up_right": "向右上转弯",
    "path_zigzag": "锯齿形",
    "path_sine_wave": "正弦波",
    "path_wave": "波浪",
    "path_bounce_left": "向左弹跳",
    "path_bounce_right": "向右弹跳",
    "path_spiral_left": "向左螺旋",
    "path_spiral_right": "向右螺旋",
    "path_spring": "弹簧",
    "path_funnel": "漏斗",
    "path_heartbeat": "心跳",
    "path_stairs_down": "向下阶梯",
    "path_decaying_wave": "衰减波",
    "path_buzzsaw": "圆锯",
    # ---- transitions ----
    "morph": "变形",
    "fade": "淡出",
    "push": "推送",
    "wipe": "擦除",
    "split": "分割",
    "reveal": "显示",
    "cut": "切出",
    "random_bars": "随机线条",
    "shape": "形状",
    "uncover": "揭开",
    "cover": "覆盖",
    "flash": "闪烁",
    "fall_over": "坠落",
    "drape": "垂帘",
    "curtains": "窗帘",
    "wind": "风",
    "prestige": "威望",
    "fracture": "断裂",
    "crush": "挤压",
    "peel_off": "剥落",
    "page_curl": "页面卷曲",
    "airplane": "飞机",
    "origami": "折纸",
    "dissolve": "溶解",
    "checkerboard": "棋盘",
    "blinds": "百叶窗",
    "clock": "时钟",
    "ripple": "涟漪",
    "honeycomb": "蜂窝",
    "glitter": "闪光",
    "vortex": "漩涡",
    "shred": "碎片",
    "switch": "切换",
    "flip": "翻转",
    "gallery": "画廊",
    "cube": "立方体",
    "doors": "门",
    "box": "盒状",
    "comb": "梳理",
    "zoom": "缩放",
    "random": "随机",
    "pan": "平移",
    "ferris_wheel": "摩天轮",
    "conveyor": "传送带",
    "rotate": "旋转",
    "window": "窗口",
    "orbit": "轨道",
    "fly_through": "穿越",
}

# zh name that differs from the English table name in a way worth flagging.
_ZH_NAME_NOTE = {
    "exit_appear": "英文表名沿用 Appear；PowerPoint 退出类界面名为「消失」",
    "entrance_fade": "界面名「淡出」；这是进入类，实际视觉是淡入",
    "emphasis_spin": "界面名「旋转」（强调类，原地转 360°）",
}

# --------------------------------------------------------------------------
# curated annotation: filter vocabulary semantics
# --------------------------------------------------------------------------
# base filter -> (mechanism kind, zh meaning, extra note)
_FILTER_SEMANTICS: Dict[str, Tuple[str, str, str]] = {
    "fade": ("fade", "整体淡入/淡出：全部像素按同一透明度曲线过渡", "最常见的进入/退出滤镜"),
    "wipe": ("wipe", "擦除：沿参数给出的方向推进一条硬边界，逐步露出或掩盖对象", "参数是方向，如 wipe(left)"),
    "blinds": ("mask", "百叶窗：按条带分组、分条推进显现", "参数 horizontal 表示横条"),
    "checkerboard": ("mask", "棋盘：按棋盘方块分批显现", "checkerboard(across) 从一侧扫到另一侧"),
    "circle": ("mask", "圆形：以圆形遮罩由中心向外扩张", "circle(in) 为扩张，circle(out) 为收缩"),
    "diamond": ("mask", "菱形：以菱形遮罩由中心向外扩张", "diamond(in)/diamond(out)"),
    "plus": ("mask", "十字形：以十字形遮罩扩张", "plus(in)/plus(out)"),
    "box": ("mask", "盒状：以矩形框由内向外（in）或由外向内（out）扩张", "box(in)/box(out)"),
    "wiggle": ("mask", "抖动式显现（早期滤镜族）", "本数据集未观测到实例，留作词表成员"),
    "randombar": ("mask", "随机线条：按随机条带逐条显现", "randombar(horizontal) 横条"),
    "strips": ("mask", "条带：斜向条带逐条显现", "参数是斜向，如 strips(downLeft)"),
    "wedge": ("mask", "楔形：以缺角扇区旋转展开", "无参数"),
    "wheel": ("mask", "轮辐：以轮子辐条旋转扫过", "wheel(n) 的 n 是辐条数"),
    "dissolve": ("mask", "溶解：像素级随机噪点显现", "无参数"),
    "barn": ("mask", "仓门：两扇（inVertical）或上下（inHorizontal）对开/合拢", "barn(inVertical)/barn(inHorizontal)"),
    "image": ("image", "整幅图像式的透明度过渡（配 prLst 使用）", "emphasis_transparency 用它 + prLst=\"opacity: 0.5\""),
    "barnout": ("mask", "仓门（反向，旧语法）", "仅旧文件可见"),
    "checkerboardout": ("mask", "棋盘（反向，旧语法）", "仅旧文件可见"),
}

# --------------------------------------------------------------------------
# curated annotation: observable overrides (keys whose visual is not capturable
# by the mechanism template)
# --------------------------------------------------------------------------
_OBSERVABLE_EXTRA: Dict[str, str] = {
    "entrance_appear": "对象瞬间出现，没有过渡过程（1ms 的 visibility 翻转），是「立即显示」的标准写法。",
    "entrance_fly": "对象从画面外沿指定方向飞入并停在版式原位；画外起点由 subtype 决定（4=自底部，2=自右侧，1=自顶部，8=自左侧）。",
    "entrance_wipe": "沿指定方向擦出，边界推进过程中逐步露出对象；方向由 subtype 决定（4=向下，2=向右，1=向上，8=向左）。",
    "entrance_fade": "对象整体由全透明渐显到完全不透明，是参考 deck 里用得最多的一种进入效果。",
    "entrance_zoom": "对象由小放大到 100%，同时常带淡入，落位后不动。",
    "entrance_split": "对象从中线向两侧（或上下）分开式展开，直到完整显示。",
    "entrance_bounce": "对象自上而下落入并在落点弹跳几下后停住。",
    "entrance_boomerang": "对象沿弧线回旋飞入，伴随旋转与轻微缩放，最后归位。",
    "entrance_spiral": "对象一边旋转一边由小放大进入，像沿螺旋靠近。",
    "entrance_swivel": "对象绕垂直轴翻转式转入（空翻），结束时正面朝向观众。",
    "entrance_peek": "对象先露出一条边，再整体滑入到位。",
    "entrance_flash_once": "对象闪现一次后固定可见，视觉上像闪一下。",
    "entrance_random_effects": "每次播放随机取一种进入效果，回读时不可复现具体效果。",
    "entrance_wheel": "以轮辐旋转扫过的方式露出对象，辐条数由参数给出。",
    "emphasis_spin": "对象原地顺时针旋转一整圈（360°），位置不变。",
    "emphasis_teeter": "对象像跷跷板一样左右小幅摆动数次后停住。",
    "emphasis_grow_shrink": "对象原地放大再缩回原尺寸（可配置放大比例）。",
    "emphasis_bold_flash": "文字短暂加粗后恢复，用于强调一行字。",
    "emphasis_change_fill_color": "对象填充色瞬间切换到指定颜色并保持。",
    "emphasis_transparency": "对象整体变半透明（默认 opacity 0.5），用 image 滤镜实现。",
    "emphasis_wave": "对象沿波浪路径小幅晃动，同时轻微旋转。",
    "exit_appear": "对象瞬间消失，没有过渡过程（visibility 翻转为 hidden）。",
    "exit_fly": "对象沿指定方向飞出画面。",
    "exit_fade": "对象整体由不透明渐隐到全透明。",
    "exit_zoom": "对象一边缩小一边淡出，最后消失。",
    "exit_wipe": "沿指定方向擦除式掩盖对象，直到完全不可见。",
}

# --------------------------------------------------------------------------
# curated annotation: extra explanation attached to transition records
# --------------------------------------------------------------------------
# Verified in the reference deck: for the same presetID, other presetSubtype
# values change the direction, and the code space is per-preset (not global).
# direction-coded presetSubtype, proven from the reference deck.
#   * entrance_wipe: four subtypes observed, each with its own filter token, and
#     the values are 2**n -> bitmask.
#   * entrance_fly: subtypes 2 and 4 observed; the anim rows start the shape at
#     ppt_x = 1+ppt_w/2 (right edge) resp. ppt_y = 1+ppt_h/2 (bottom edge), i.e.
#     origin-edge coded.  Top/left are NOT proven and are deliberately absent.
# presetSubtype semantics are *proved*, not guessed: the ppt-master manifest ships
# one complete PowerPoint-authored row per Effect-Option value for every effect
# whose subtype actually varies (36 presets, 115 options).  build_option_variants()
# extracts value -> subtype/filter/row from those rows, and
# classify_subtype() turns that into one of four verdicts:
#
#   direction_bitmask - the option is `direction`, every subtype is a bit sum of
#                       {1,2,4,8} and the four cardinal names solve uniquely, so
#                       the encoding is a direction bitmask (fly/crawl/wipe/
#                       strips/peek in both the entrance and the exit gallery)
#   other             - subtype is option-determined but not a direction bitmask
#                       (in/out, horizontal/vertical, orientation+direction,
#                        zoom presets, wheel spoke count); the exact table lives
#                       in option_variants / subtype_by_option
#   unknown           - a direction/amount option exists but the source ships no
#                       variant row, so the encoding cannot be proven here
#   fixed             - no option in the source produces a variant row; the
#                       canonical subtype is the only one the table knows
#
# The reference deck is used as *corroboration* only (its triples are listed in
# subtype_variants); the source rows are the primary evidence.
_DIRECTION_BIT = {"up": 1, "right": 2, "down": 4, "left": 8}
_VARIANT_OPTION_NAMES = ("direction", "amount")

# effects whose variant rows never carry a filter (the direction lives in the
# motion expression) still need their deck corroboration spelled out.
_SUBTYPE_NOTES: Dict[str, str] = {
    "entrance_fly": "8 个方向变体齐全（含 4 个斜向）；subtype 是方向位掩码，斜向为两个基数位之和（up_left=9=1+8）。",
    "entrance_wipe": "4 个方向变体齐全；subtype 是方向位掩码，且 filter 与方向一一对应。",
    "entrance_peek": "注意方向与 filter 是**反向**的：direction=up 时 filter=wipe(down)（从上方窥视＝擦除边界向下推进）。",
    "exit_peek": "退出类的 filter 方向与 direction 同向（与 entrance_peek 相反），不要互相套用。",
    "entrance_strips": "只提供 4 个斜向变体；由四角数值（9/3/6/12）可唯一解出基数位 up=1/right=2/down=4/left=8。",
    "entrance_split": "subtype 同时编码 orientation 与 direction（21/26/37/42），不是可加位掩码，按 option_variants 查表。",
    "entrance_zoom": "subtype 在 16/32 基础上叠加修饰位（272/528/288/36），按 option_variants 查表，不要自行做加法。",
    "exit_zoom": "与 entrance_zoom 的修饰位不同（in_bottom=20、out_center=544），退出类必须用自己的表。",
    "entrance_wheel": "amount 与 subtype 数值相同（1/2/3/4/8），但这是 quantity 编码，不是方向位。",
}

_TRANSITION_NOTE: Dict[str, str] = {
    "morph": "参考 deck 的全部 52 页都用它；p159 命名空间，必须包在 mc:AlternateContent/mc:Choice 里并给 p:fade 兜底。",
    "fade": "唯一被 ISO 与所有扩展命名空间共用的兜底效果（mc:Fallback 里写它）。",
    "shape": "同一个键通过 effect_options.shape 切换 p:circle / p:diamond / p:plus 三个 ISO 元素。",
    "clock": "默认 p:wheel spokes=1；style=wedge 时换成 ISO 的 p:wedge，style=counterclockwise 时换成 p14:wheelReverse。",
    "box": "ISO 的 p:zoom；注意与现代画廊里的 zoom（p14:warp）不是同一个元素。",
    "zoom": "p14:warp，现代画廊的「缩放」；ISO 里没有 warp，兜底为 p:fade。",
    "flash": "p14:flash；ISO 的 p:newsflash 是早期等价物，本仓库不产出 p:newsflash。",
    "uncover": "p:pull（ISO），中文界面叫「揭开」。",
    "reveal": "p14:reveal；与 ISO 的 wipe/pull 不同，属扩展命名空间。",
    "page_curl": "prst=pageCurlSingle/Double、invX 控制方向；全部是 p15 扩展属性。",
    "fly_through": "唯一带布尔 Effect Option（hasBounce）的切换。",
    "ferris_wheel": "元素名是 p14:ferris，不是 gallery key 的拼写。",
}

# --------------------------------------------------------------------------
# small helpers
# --------------------------------------------------------------------------


def _sha256(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as fh:
        for chunk in iter(lambda: fh.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def _find_line(text: str, needle: str, start: int = 0, nth: int = 1) -> Optional[int]:
    """1-based line number of the nth occurrence of ``needle`` at or after ``start``."""
    pos = start
    for _ in range(nth):
        pos = text.find(needle, pos)
        if pos < 0:
            return None
        pos += len(needle)
    return text.count("\n", 0, pos - len(needle)) + 1


def _seconds(ms: Optional[int]) -> Optional[str]:
    if ms is None:
        return None
    text = f"{ms / 1000:.3f}".rstrip("0").rstrip(".")
    return text + " 秒"


def load_ppt_master(src: Path) -> Dict[str, Any]:
    """Import the two ppt-master modules and return them by name."""
    if not (src / "pptx_animations.py").is_file():
        raise SystemExit(
            f"[build_vocab] ppt-master scripts not found at {src}\n"
            f"              pass --ppt-master <dir> pointing at ppt-master/scripts"
        )
    sys.path.insert(0, str(src))
    modules: Dict[str, Any] = {}
    for name in ("pptx_animations", "pptx_transitions"):
        spec = importlib.util.spec_from_file_location(name, src / f"{name}.py")
        if spec is None or spec.loader is None:  # pragma: no cover - defensive
            raise SystemExit(f"[build_vocab] cannot load {name}.py")
        module = importlib.util.module_from_spec(spec)
        sys.modules[name] = module
        spec.loader.exec_module(module)
        modules[name] = module
    return modules


# --------------------------------------------------------------------------
# deck evidence
# --------------------------------------------------------------------------


def scan_deck(deck_dir: Path) -> Optional[Dict[str, Any]]:
    """Read the unpacked reference deck and collect playback facts.

    Returns ``None`` when the deck is not unpacked on this machine; the
    generators then write ``deck: null`` instead of failing, so the data set
    stays buildable on a machine that only has the ppt-master tables.
    """
    if not deck_dir or not deck_dir.is_dir():
        return None
    p_ctn = f"{{{PML_NS}}}cTn"
    p_anim = f"{{{PML_NS}}}animEffect"
    p_timing = f"{{{PML_NS}}}timing"
    slides = sorted(
        (p for p in deck_dir.glob("*.xml")),
        key=lambda p: (int(re.sub(r"\D", "", p.stem) or 0), p.name),
    )
    if not slides:
        return None

    triples: Dict[Tuple[str, int, int], Dict[str, Any]] = {}
    filters: Dict[str, int] = {}
    media: Dict[Tuple[int, int], int] = {}
    with_timing = 0
    with_objects = 0
    with_morph = 0
    with_altcontent = 0
    transition_attrs: Dict[str, int] = {}
    transition_markup: Dict[str, str] = {}
    bld = 0
    for path in slides:
        raw = path.read_text(encoding="utf-8")
        if "<p:timing" in raw:
            with_timing += 1
        if "p159:morph" in raw:
            with_morph += 1
        if "AlternateContent" in raw:
            with_altcontent += 1
        if "bldLst" in raw:
            bld += 1
        for match in re.finditer(r"<mc:AlternateContent[^>]*>.*?</mc:AlternateContent>", raw, re.S):
            snippet = match.group(0)
            effect = re.search(r"<p(?:14|15|159):([A-Za-z]+)", snippet)
            if effect and effect.group(1) not in transition_markup:
                transition_markup[effect.group(1)] = " ".join(snippet.split())
        for match in re.finditer(r"<p:transition([^>]*)>", raw):
            transition_attrs[match.group(1).strip()] = transition_attrs.get(match.group(1).strip(), 0) + 1
        root = ET.fromstring(raw)
        has_object = False
        for ctn in root.iter(p_ctn):
            klass = ctn.get("presetClass")
            try:
                pid = int(ctn.get("presetID", ""))
            except ValueError:
                pid = None
            try:
                sub = int(ctn.get("presetSubtype", ""))
            except ValueError:
                sub = None
            if klass == "mediacall":
                if pid is not None:
                    media[(pid, sub if sub is not None else 0)] = media.get((pid, sub if sub is not None else 0), 0) + 1
                continue
            if klass not in CLASS_ORDER or pid is None or sub is None:
                continue
            has_object = True
            entry = triples.setdefault(
                (klass, pid, sub),
                {"count": 0, "slides": [], "filters": {}},
            )
            entry["count"] += 1
            if path.name not in entry["slides"]:
                entry["slides"].append(path.name)
            for ae in ctn.iter(p_anim):
                flt = ae.get("filter")
                if flt:
                    entry["filters"][flt] = entry["filters"].get(flt, 0) + 1
                    filters[flt] = filters.get(flt, 0) + 1
        if has_object:
            with_objects += 1

    return {
        "path": str(deck_dir),
        "slide_count": len(slides),
        "slides_with_timing": with_timing,
        "slides_with_object_animation": with_objects,
        "slides_with_p159_morph": with_morph,
        "slides_with_mc_alternatecontent": with_altcontent,
        "slides_with_bldlst": bld,
        "transition_attr_forms": dict(sorted(transition_attrs.items())),
        "transition_markup": transition_markup,
        "triples": {f"{k[0]}|{k[1]}|{k[2]}": v for k, v in sorted(triples.items())},
        "filters": dict(sorted(filters.items())),
        "media_calls": {f"{k[0]}/{k[1]}": v for k, v in sorted(media.items())},
    }


# --------------------------------------------------------------------------
# animations
# --------------------------------------------------------------------------


def _row_signature(row: ET.Element) -> Dict[str, Any]:
    """Behaviour signature of one PowerPoint-authored p:cTn row."""
    tags: List[str] = []
    attrs: List[str] = []
    filters: List[Optional[str]] = []
    transition_attrs: List[Optional[str]] = []
    prlst: List[Optional[str]] = []
    path_data: List[Optional[str]] = []
    for element in row.iter():
        local = element.tag.split("}")[-1]
        if local in ("animEffect", "anim", "animClr", "animMotion", "animRot", "animScale", "set", "cmd"):
            tags.append(local)
            if local == "animEffect":
                filters.append(element.get("filter"))
                transition_attrs.append(element.get("transition"))
                prlst.append(element.get("prLst"))
            if local == "animMotion":
                path_data.append(element.get("path"))
        if local == "attrName" and element.text:
            attrs.append(element.text.strip())
    return {
        "behavior_tags": sorted(set(tags)),
        "attr_names": sorted(set(attrs)),
        "filters": [f for f in filters if f],
        "transition_attrs": sorted({t for t in transition_attrs if t}),
        "prlst": [p for p in prlst if p],
        "motion_paths": [p for p in path_data if p],
    }


def _mechanisms(sig: Dict[str, Any]) -> List[str]:
    """Mechanism families that actually produce the visual (boilerplate excluded)."""
    mechs = set()
    attrs = set(sig["attr_names"])
    tags = set(sig["behavior_tags"])
    for flt in sig["filters"]:
        base = flt.split("(")[0]
        kind = _FILTER_SEMANTICS.get(base, ("mask", "", ""))[0]
        mechs.add(kind)
    if "animClr" in tags:
        mechs.add("color")
    if "animScale" in tags or ("ppt_w" in attrs and "ppt_h" in attrs):
        mechs.add("scale")
    if "animRot" in tags:
        mechs.add("rotate")
    if "animMotion" in tags:
        mechs.add("path")
    if "ppt_x" in attrs or "ppt_y" in attrs:
        if "animMotion" not in tags:
            mechs.add("translate")
    if sig["prlst"]:
        mechs.add("opacity")
    if any(a.startswith("3d.") for a in attrs):
        mechs.add("3d")
    # set-only rows: visibility flips are boilerplate, colour/text state is not
    if tags == {"set"} and not mechs:
        if attrs & {"style.color", "fillcolor", "fill.type", "stroke.color", "fill.on"}:
            mechs.add("color")
        elif attrs & {"style.fontWeight", "style.fontStyle", "style.textDecorationUnderline", "style.fontFamily", "style.fontSize"}:
            mechs.add("text_state")
        elif "style.opacity" in attrs:
            mechs.add("opacity")
        elif "style.visibility" in attrs:
            mechs.add("visibility")
    if tags == {"set"} and mechs and attrs and "style.visibility" in attrs and len(mechs) == 1 and mechs == {"color"}:
        pass
    return sorted(mechs)


_MECH_ZH = {
    "fade": "整体淡入淡出",
    "wipe": "擦除式边界推进",
    "mask": "蒙版分块显现",
    "translate": "位移",
    "scale": "缩放",
    "rotate": "旋转",
    "color": "颜色变化",
    "opacity": "透明度变化",
    "text_state": "字形/字色状态切换",
    "path": "沿路径移动",
    "3d": "3D 变换",
    "visibility": "可见性切换",
}

_FILTER_ARG_ZH = {
    "down": "向下",
    "up": "向上",
    "left": "向左",
    "right": "向右",
    "horizontal": "横向",
    "inVertical": "垂直对开",
    "inHorizontal": "水平对开",
    "across": "横扫",
    "in": "向内",
    "out": "向外",
    "downLeft": "向左下",
    "center": "由中心",
}


def _filter_zh(flt: str) -> str:
    base, _, arg = flt.partition("(")
    arg = arg.rstrip(")")
    meta = _FILTER_SEMANTICS.get(base)
    label = meta[1] if meta else f"{base} 滤镜"
    if arg:
        label += f"（参数 {arg}＝{_FILTER_ARG_ZH.get(arg, arg)}）"
    return label


def observable_zh(entry: Dict[str, Any]) -> str:
    """One plain-Chinese sentence describing what plays.

    Generated from the mechanism set, the filter and the class, with the
    hand-written overrides in ``_OBSERVABLE_EXTRA`` taking precedence.  Always
    reported as ``observable_confidence="inferred"``: the sentence is an
    interpretation of the behaviour tree, not a string PowerPoint stores.
    """
    key = entry["key"]
    if key in _OBSERVABLE_EXTRA:
        return _OBSERVABLE_EXTRA[key]
    klass = entry["class"]
    mechs = entry["mechanisms"]
    filters = entry["filters"]
    duration = _seconds(entry["default_duration_ms"])
    speed = f"，约 {duration}" if duration else "，时长由上层调度决定"

    if klass == "path":
        zh = entry["name_zh"]
        geom = f"「{zh}」" if zh else f"「{entry['name_en']}」"
        return f"对象沿{geom}轨迹移动{speed}，播完停在轨迹终点（动作路径默认不回到原位）。"

    core: List[str] = []
    if "fade" in mechs:
        core.append("整体淡入淡出")
    for flt in filters:
        base = flt.split("(")[0]
        if base == "fade":
            continue
        core.append(_filter_zh(flt))
    if "opacity" in mechs:
        core.append("透明度过渡")
    if "color" in mechs:
        core.append("颜色/填充切换")
    if "text_state" in mechs:
        core.append("字形或字色状态切换")
    if "3d" in mechs:
        core.append("3D 视角变换")
    move: List[str] = []
    if "translate" in mechs:
        move.append("位移")
    if "scale" in mechs:
        move.append("缩放")
    if "rotate" in mechs:
        move.append("旋转")
    if "path" in mechs:
        move.append("短路径摆动")

    if klass == "entr":
        if not core and move:
            body = "对象从画面外以「" + "+".join(move) + "」的方式进场"
        elif core and move:
            body = "以「" + "、".join(core) + "」进场，同时伴随" + "+".join(move)
        else:
            body = "以「" + "、".join(core or ["可见性切换"]) + "」进场"
        return f"{body}{speed}；播完停在版式原位，后续内容不受影响。"

    if klass == "exit":
        if not core and move:
            body = "对象以「" + "+".join(move) + "」的方式离场"
        elif core and move:
            body = "以「" + "、".join(core) + "」离场，同时伴随" + "+".join(move)
        else:
            body = "以「" + "、".join(core or ["可见性切换"]) + "」离场"
        return f"{body}{speed}；播完对象保持不可见。"

    # emphasis: stays in place, only appearance changes
    if not core and not move:
        body = "对象外观状态切换"
    elif core and move:
        body = "原地以「" + "、".join(core) + "」变化，同时伴随" + "+".join(move)
    elif core:
        body = "原地以「" + "、".join(core) + "」变化"
    else:
        body = "原地以「" + "+".join(move) + "」的方式变化"
    return f"{body}{speed}；位置不变。"


def build_presets(modules: Dict[str, Any], src: Path, deck: Optional[Dict[str, Any]]) -> Dict[str, Any]:
    anim_mod = modules["pptx_animations"]
    native = anim_mod._load_native_animations()
    manifest_path = src / "pptx_animation_presets.json"
    manifest_text = manifest_path.read_text(encoding="utf-8")
    loader_text = (src / "pptx_animations.py").read_text(encoding="utf-8")
    loader_line = _find_line(loader_text, "def _load_native_animations")
    check_line = _find_line(loader_text, "if row.get('presetClass') != spec['presetClass']")
    manifest = json.loads(manifest_text)
    raw_by_key = {row["key"]: row for row in manifest["effects"]}

    deck_triples = (deck or {}).get("triples", {})

    records: List[Dict[str, Any]] = []
    for key in sorted(
        native,
        key=lambda k: (
            CLASS_ORDER.index(CLASS_BY_CATEGORY[native[k]["category"]]),
            native[k]["presetID"],
            native[k]["presetSubtype"],
            k,
        ),
    ):
        spec = native[key]
        klass = CLASS_BY_CATEGORY[spec["category"]]
        raw = raw_by_key[key]
        row = ET.fromstring(spec["rowXml"])
        if row.tag != f"{{{PML_NS}}}cTn":
            raise SystemExit(f"[build_vocab] {key}: row is not p:cTn")
        # re-assert the triple straight off the serialized row (independent of
        # the loader's own check) before anything is written.
        if (
            row.get("presetClass") != spec["presetClass"]
            or int(row.get("presetID", "-1")) != spec["presetID"]
            or int(row.get("presetSubtype", "-1")) != spec["presetSubtype"]
        ):
            raise SystemExit(f"[build_vocab] {key}: row triple disagrees with loader")

        signature = _row_signature(row)
        mechs = _mechanisms(signature)

        # parameterise the shape id so the row can be re-targeted
        skeleton = _parameterise_row(spec["rowXml"])

        triple = f"({spec['presetClass']},{spec['presetID']},{spec['presetSubtype']})"
        deck_key = f"{spec['presetClass']}|{spec['presetID']}|{spec['presetSubtype']}"
        hit = deck_triples.get(deck_key)
        variants = _subtype_variants(deck_triples, spec["presetClass"], spec["presetID"], spec["presetSubtype"])
        option_data = build_option_variants(raw)
        subtype_info = classify_subtype(raw, option_data, hit["count"] if hit else 0)
        manifest_line = _find_line(manifest_text, f'"key": "{key}"')
        source = (
            f"pptx_animation_presets.json:{manifest_line} (effects[i].key={key}); "
            f"triple={triple} re-verified against row_xml in pptx_animations.py:{check_line}-282; "
            f"row_xml is the PowerPoint-authored p:cTn"
        )
        if hit:
            source += f"; deck: {', '.join(hit['slides'])} x{hit['count']}"

        entry: Dict[str, Any] = {
            "key": key,
            "class": klass,
            "class_zh": CLASS_ZH[klass],
            "preset_id": spec["presetID"],
            "preset_subtype": spec["presetSubtype"],
            "triple": triple,
            "name_en": spec["name"],
            "name_zh": _ZH_PRESET.get(key),
            "name_zh_confidence": "inferred" if key in _ZH_PRESET else None,
            "name_zh_source": "PowerPoint zh-CN UI (knowledge; no machine-readable local source)" if key in _ZH_PRESET else None,
            "mso_effect_id": spec["msoEffectId"],
            "family": mechs[0] if len(mechs) == 1 else ("composite" if mechs else "visibility"),
            "family_zh": "复合（" + "+".join(_MECH_ZH.get(m, m) for m in mechs) + "）" if len(mechs) > 1 else _MECH_ZH.get(mechs[0] if mechs else "visibility", "可见性切换"),
            "mechanisms": mechs,
            "filter": spec["filter"],
            "filters": signature["filters"],
            "transition_attrs": signature["transition_attrs"],
            "prlst": signature["prlst"],
            "behavior_tags": signature["behavior_tags"],
            "attr_names": signature["attr_names"],
            "default_duration_ms": spec.get("defaultDurationMs"),
            "duration_scalable": spec.get("durationScalable", False),
            "effect_options": raw.get("effect_options", {}),
            "xml_skeleton": skeleton,
            "xml_root": "cTn",
            "xml_namespace": PML_NS,
            "skeleton_placeholders": ["{SPID}"],
            "motion_path": signature["motion_paths"][0] if signature["motion_paths"] else None,
            "observable": observable_zh(
                {
                    "key": key,
                    "class": klass,
                    "mechanisms": mechs,
                    "filters": signature["filters"],
                    "default_duration_ms": spec.get("defaultDurationMs"),
                    "name_en": spec["name"],
                    "name_zh": _ZH_PRESET.get(key),
                }
            ),
            "observable_confidence": "inferred",
            "appears_in_deck": bool(hit),
            "deck_usage_count": hit["count"] if hit else 0,
            "deck_slides": hit["slides"] if hit else [],
            "subtype_variants": variants,
            "subtype_by_option": option_data["subtype_by_option"],
            "option_variants": option_data["option_variants"],
            "subtype_rule": subtype_info["subtype_rule"],
            "subtype_map": subtype_info["subtype_map"],
            "subtype_map_semantics": subtype_info["subtype_map_semantics"],
            "subtype_map_complete": subtype_info["subtype_map_complete"],
            "subtype_map_confidence": subtype_info["subtype_map_confidence"],
            "subtype_map_evidence": subtype_info["subtype_map_evidence"],
            "subtype_map_derivation": subtype_info.get("subtype_map_derivation"),
            "source": source,
            "confidence": "verified",
            "field_confidence": {
                "class": "verified",
                "triple": "verified",
                "name_en": "verified",
                "filter": "verified",
                "behavior_tree": "verified",
                "xml_skeleton": "verified",
                "name_zh": "inferred" if key in _ZH_PRESET else None,
                "observable": "inferred",
            },
        }
        if key in _SUBTYPE_NOTES:
            entry["subtype_note"] = _SUBTYPE_NOTES[key]
        if subtype_info.get("subtype_unknown_reason"):
            entry["subtype_unknown_reason"] = subtype_info["subtype_unknown_reason"]
        if key in _ZH_NAME_NOTE:
            entry["name_zh_note"] = _ZH_NAME_NOTE[key]
        records.append(entry)

    counts = {"total": len(records)}
    for klass in CLASS_ORDER:
        counts[CATEGORY_BY_CLASS[klass]] = sum(1 for r in records if r["class"] == klass)
    counts["with_name_zh"] = sum(1 for r in records if r["name_zh"])
    counts["appears_in_deck"] = sum(1 for r in records if r["appears_in_deck"])

    aliases = {}
    for alias, target in sorted(anim_mod.ANIMATION_ALIASES.items()):
        options = anim_mod.ANIMATION_ALIAS_OPTIONS.get(alias, {})
        alias_line = _find_line(loader_text, "'" + alias + "': '" + target + "'")
        aliases[alias] = {
            "canonical": target,
            "implied_effect_options": options,
            "source": f"pptx_animations.py:{alias_line} (ANIMATION_ALIASES)",
        }

    doc = {
        "schema_version": 1,
        "title": "acadeck OOXML animation preset vocabulary (PowerPoint-authored)",
        "what_this_is": (
            "The semantic mapping that the OOXML specification does not contain: presetClass/presetID/"
            "presetSubtype -> real PowerPoint effect, with a minimal, replayable p:cTn row."
        ),
        "generated_by": "skills/acadeck/scripts/build_vocab.py",
        "generated_from": {
            "preset_table": str(manifest_path),
            "preset_table_sha256": _sha256(manifest_path),
            "loader": f"{src / 'pptx_animations.py'}:{loader_line} (_load_native_animations)",
            "loader_triple_check": f"{src / 'pptx_animations.py'}:{check_line}-282",
            "manifest_version": manifest.get("version"),
            "manifest_source": manifest.get("source"),
            "deck": (deck or {}).get("path"),
            "deck_slide_count": (deck or {}).get("slide_count"),
        },
        "counts": counts,
        "class_map": {
            "entr": {"category": "entrance", "key_prefix": "entrance_", "zh": "进入"},
            "emph": {"category": "emphasis", "key_prefix": "emphasis_", "zh": "强调"},
            "exit": {"category": "exit", "key_prefix": "exit_", "zh": "退出"},
            "path": {"category": "path", "key_prefix": "path_", "zh": "动作路径"},
        },
        "confidence_policy": {
            "record_level": (
                "'verified' = key/class/triple/filter/behavior tree/xml_skeleton come from a "
                "PowerPoint-authored row in pptx_animation_presets.json and the triple was "
                "re-asserted from the serialized row. No record in this file could be upgraded by "
                "reading the spec alone: pml.xsd types presetID as xsd:int and leaves the mapping out."
            ),
            "field_level": (
                "name_zh / name_zh_confidence / observable_confidence are per-field. No record "
                "carries a machine-verified Chinese name because PowerPoint's zh-CN resources "
                "(2052/PPINTL.DLL) are a packed blob; those fields are explicitly 'inferred' or null."
            ),
            "null_rule": "name_zh is null rather than guessed when the UI name could not be pinned down.",
        },
        "subtype_rule_legend": {
            "direction_bitmask": (
                "Effect Option 'direction' produces variant rows whose presetSubtype values are bit "
                "sums of {1,2,4,8}; subtype_map gives the proven up/right/down/left bits and "
                "subtype_map_derivation says whether they were direct (all four appeared) or solved "
                "from corner variants (strips)."
            ),
            "other": (
                "subtype is determined by an enumerated Effect Option but is not a direction "
                "bitmask (in/out, horizontal/vertical, orientation+direction, zoom modifiers, wheel "
                "spoke count). The exact table is subtype_by_option / option_variants; subtype_map "
                "stays empty because no single bit layout exists."
            ),
            "unknown": (
                "a direction/amount option exists but the PowerPoint-authored table ships no variant "
                "row, so the encoding cannot be proven from local material; subtype_unknown_reason "
                "states exactly what is missing."
            ),
            "fixed": (
                "no Effect Option produces a variant row for this preset, so the canonical "
                "preset_subtype is the only value the table knows."
            ),
        },
        "option_variants_note": (
            "option_variants[] is the strongest evidence in this file: for every Effect-Option value "
            "the ppt-master manifest ships a complete PowerPoint-authored p:cTn row, and each entry "
            "here is that row (spid replaced by {SPID}) plus its presetSubtype/filter. When you need "
            "a direction or amount variant, copy the matching variant skeleton instead of editing "
            "presetSubtype by hand."
        ),
        "family_rule": (
            "mechanisms[] lists every mechanism that actually produces the visual (visibility "
            "boilerplate excluded); family is the single mechanism, 'composite' when more than one "
            "applies, 'visibility' for a pure set-style row."
        ),
        "skeleton_convention": (
            "xml_skeleton is the exact PowerPoint-authored p:cTn row, single-line, with the target "
            "shape id replaced by {SPID}. Replace {SPID} with an integer shape id, renumber every "
            "p:cTn@id inside the row so ids are unique in the slide, and wrap it in the p:timing "
            "skeleton documented in references/10-animation-vocabulary.md."
        ),
        "coverage": {
            "in_scope": "object animations (presetClass entr/emph/exit/path) - 203 PowerPoint-authored presets",
            "out_of_scope": {
                "mediacall": (
                    "media play/pause/stop commands (presetClass=\"mediacall\") are timing nodes, not "
                    "object effects: they wrap p:cmd (playFrom / togglePause / stop) and target a "
                    "media shape. The reference deck has 14 of them (presetID 1 = play, 2 = pause "
                    "toggle); a validator must not treat them as unknown object presets."
                ),
                "verb": "OLE verb dispatch (presetClass=\"verb\"), needs an OLE object target",
                "media_only_mso_effects": manifest.get("source", {}).get("media_only_effect_ids", []),
                "build_paragraph": "paragraph/text-range builds (p:bldP + iterate) are out of scope; this table targets whole shapes",
            },
            "expected_behavior": "An unknown presetClass or a presetID outside this table must fail loudly, except mediacall/verb which are recognized and skipped by design.",
        },
        "deck_evidence": deck,
        "compatibility_aliases": aliases,
        "presets": records,
    }
    return doc


def build_option_variants(manifest_row: Dict[str, Any]) -> Dict[str, Any]:
    """Extract the PowerPoint-authored row behind every Effect-Option value.

    The manifest embeds a complete ``p:cTn`` row per option value for the
    presets whose subtype actually varies, so this is first-hand evidence for
    "option X -> subtype Y" instead of an inference.
    """
    variants: List[Dict[str, Any]] = []
    by_option: Dict[str, Dict[str, int]] = {}
    incomplete: List[str] = []
    options = manifest_row.get("effect_options") or {}
    for name, spec in options.items():
        values = spec.get("values") if isinstance(spec, dict) else None
        if not isinstance(values, dict) or not values:
            if isinstance(spec, dict) and name in _VARIANT_OPTION_NAMES:
                incomplete.append(name)
            continue
        row_values = {str(v): row for v, row in values.items() if isinstance(row, str) and row.startswith("<")}
        if not row_values:
            if name in _VARIANT_OPTION_NAMES:
                incomplete.append(name)
            continue
        by_option[name] = {}
        for value, row_xml in row_values.items():
            row = ET.fromstring(row_xml)
            if row.tag != f"{{{PML_NS}}}cTn":
                raise SystemExit(f"[build_vocab] variant row for {name}={value} is not p:cTn")
            signature = _row_signature(row)
            by_option[name][value] = int(row.get("presetSubtype", "-1"))
            variants.append(
                {
                    "option": name,
                    "value": value,
                    "preset_subtype": int(row.get("presetSubtype", "-1")),
                    "filter": signature["filters"][0] if signature["filters"] else None,
                    "transition_attrs": signature["transition_attrs"],
                    "behavior_tags": signature["behavior_tags"],
                    "default_duration_ms": None,
                    "xml_skeleton": _parameterise_row(row_xml),
                }
            )
        if len(row_values) < len(values):
            incomplete.append(name)
    return {
        "option_variants": variants,
        "subtype_by_option": by_option,
        "option_variants_incomplete": incomplete,
    }


def _solve_direction_bits(sub_by_value: Dict[str, int]) -> Optional[Tuple[Dict[str, int], str]]:
    """Recover the cardinal bit assignment from direction-named variants.

    Accepts names built from up/down/left/right tokens (``up``, ``down_left``…)
    whose subtype must equal the sum of the matching bits.  Tries all 24
    assignments and returns the unique consistent one, so a corner-only effect
    such as Strips still yields the full cardinal map.
    """
    import itertools

    tokens = list(_DIRECTION_BIT)
    names = [(name.split("_"), value) for name, value in sub_by_value.items()]
    if any(token not in tokens for parts, _value in names for token in parts):
        return None
    solutions = []
    for perm in itertools.permutations((1, 2, 4, 8)):
        assignment = dict(zip(tokens, perm))
        if all(
            sum(assignment[token] for token in parts) == value
            for parts, value in names
        ):
            solutions.append(assignment)
    if len(solutions) != 1:
        return None
    assignment = solutions[0]
    # the cardinal names that actually appear decide whether the map is direct
    appearance = "direct" if all(name in sub_by_value for name in tokens) else "solved_from_corners"
    return assignment, appearance


def classify_subtype(manifest_row: Dict[str, Any], option_data: Dict[str, Any], deck_hits: int) -> Dict[str, Any]:
    """Four-way verdict on how presetSubtype behaves for one preset."""
    by_option: Dict[str, Dict[str, int]] = option_data["subtype_by_option"]
    direction = by_option.get("direction") or {}
    variants = option_data["option_variants"]

    if direction:
        solved = _solve_direction_bits(direction)
        if solved is not None:
            assignment, appearance = solved
            evidence = (
                "ppt-master manifest ships one PowerPoint-authored row per direction "
                f"({len(direction)} variants: "
                + ", ".join(f"{value}={subtype}" for value, subtype in direction.items())
                + f"); subtype is a direction bitmask, cardinal map {appearance}"
            )
            if deck_hits:
                evidence += f"; corroborated by {deck_hits} deck row(s)"
            return {
                "subtype_rule": "direction_bitmask",
                "subtype_map": assignment,
                "subtype_map_semantics": "direction_bitmask",
                "subtype_map_complete": appearance == "direct",
                "subtype_map_derivation": appearance,
                "subtype_map_confidence": "verified",
                "subtype_map_evidence": evidence,
            }

    if variants:
        table = ", ".join(
            f"{item['option']}={item['value']}->{item['preset_subtype']}" for item in variants[:10]
        )
        if len(variants) > 10:
            table += ", …"
        return {
            "subtype_rule": "other",
            "subtype_map": {},
            "subtype_map_semantics": "effect_option",
            "subtype_map_complete": not option_data["option_variants_incomplete"],
            "subtype_map_derivation": "option_table",
            "subtype_map_confidence": "verified",
            "subtype_map_evidence": (
                "subtype 由枚举型 Effect Option 决定，但编码不是方向位掩码；"
                f"精确映射见 option_variants / subtype_by_option（{table}）"
            ),
        }

    if option_data["option_variants_incomplete"]:
        names = ", ".join(option_data["option_variants_incomplete"])
        return {
            "subtype_rule": "unknown",
            "subtype_map": {},
            "subtype_map_semantics": None,
            "subtype_map_complete": False,
            "subtype_map_confidence": None,
            "subtype_map_evidence": None,
            "subtype_unknown_reason": (
                f"存在数值型变体参数（{names}），但 ppt-master 的 PowerPoint 表没有给出对应变体行，"
                "无法证明 subtype 是否随参数变化；本机没有第二份可对照的 PowerPoint 产物"
            ),
        }

    return {
        "subtype_rule": "fixed",
        "subtype_map": {},
        "subtype_map_semantics": None,
        "subtype_map_complete": True,
        "subtype_map_confidence": "verified",
        "subtype_map_evidence": (
            "该效果的 Effect Options 不产生任何变体行（源表里没有 direction/amount 变体行），"
            "规范 subtype 就是表内唯一取值"
        ),
    }


def _subtype_variants(
    deck_triples: Dict[str, Any],
    preset_class: str,
    preset_id: int,
    canonical_subtype: int,
) -> List[Dict[str, Any]]:
    """Other presetSubtype values seen in the reference deck for the same presetID.

    ``presetSubtype`` is a *per-preset* code space: the deck proves subtype 4
    means "from bottom" for Fly but "wipe down" for Wipe, so this evidence is
    reported instead of being generalised into a numeric rule.
    """
    out: List[Dict[str, Any]] = []
    for key, payload in sorted(deck_triples.items()):
        klass, pid, sub = key.split("|")
        if klass != preset_class or int(pid) != preset_id or int(sub) == canonical_subtype:
            continue
        out.append(
            {
                "preset_subtype": int(sub),
                "deck_usage_count": payload["count"],
                "deck_slides": payload["slides"],
                "filters": payload["filters"],
            }
        )
    return out


def _parameterise_row(row_xml: str) -> str:
    """Replace the concrete target shape id with {SPID} and normalise prefixes."""
    row = ET.fromstring(row_xml)
    for target in row.iter():
        if target.tag.split("}")[-1] == "spTgt" and target.get("spid") is not None:
            target.set("spid", "{SPID}")
    ET.register_namespace("p", PML_NS)
    ET.register_namespace("a", A_NS)
    return ET.tostring(row, encoding="unicode", short_empty_elements=True)


# --------------------------------------------------------------------------
# transitions
# --------------------------------------------------------------------------


def _escape_attrs(attrs: Dict[str, Any]) -> str:
    return "".join(f' {name}="{value}"' for name, value in attrs.items())


def build_transitions(modules: Dict[str, Any], src: Path, deck: Optional[Dict[str, Any]]) -> Dict[str, Any]:
    tr = modules["pptx_transitions"]
    text = (src / "pptx_transitions.py").read_text(encoding="utf-8")
    specs_line = _find_line(text, "_TRANSITION_SPECS: dict[str, dict[str, Any]] = {")
    gallery_line = _find_line(text, "_TRANSITION_KEYS_BY_CATEGORY = {")
    options_line = _find_line(text, "_TRANSITION_EFFECT_OPTIONS: dict[str, dict[str, dict[str, Any]]] = {")
    native_line = _find_line(text, "NATIVE_TRANSITIONS: dict[str, dict[str, Any]] = {}")
    default_duration = tr.DEFAULT_TRANSITION_DURATION

    deck_attrs = (deck or {}).get("transition_attr_forms", {})
    deck_morph_slides = (deck or {}).get("slides_with_p159_morph")

    records: List[Dict[str, Any]] = []
    iso_reachable: Dict[str, List[str]] = {}
    for gallery in tr.TRANSITION_CATEGORIES:
        for order, key in enumerate(tr._TRANSITION_KEYS_BY_CATEGORY[gallery], start=1):
            prefix, namespace, element, attrs, fallback = tr._effect_spec(key, None)
            info = tr.NATIVE_TRANSITIONS[key]
            option_contract = {
                name: {
                    "type": raw["type"],
                    "default": raw["default"],
                    "values": list(raw["values"]),
                }
                for name, raw in info["effectOptions"].items()
            }
            variants = _transition_variants(tr, key)
            iso_elements = sorted({v["element"] for v in variants if v["namespace"] == "p" and v["element"] in ISO_TRANSITION_ELEMENTS})
            if iso_elements:
                iso_reachable[key] = iso_elements
            is_iso = prefix == "p" and element in ISO_TRANSITION_ELEMENTS
            spec_line = _find_line(text, f'    "{key}": {{', start=text.find("_TRANSITION_SPECS"))
            option_key_line = _find_line(text, f'    "{key}": {{', start=text.find("_TRANSITION_EFFECT_OPTIONS"))
            skeleton = _transition_skeleton(prefix, namespace, element, attrs, fallback)
            source = (
                f"pptx_transitions.py:{spec_line} (_TRANSITION_SPECS['{key}']); "
                f"gallery={gallery}@{gallery_line} order {order}; "
                f"NATIVE_TRANSITIONS registry line {native_line}; "
                f"element/attrs from _effect_spec() defaults"
            )
            if option_key_line:
                source += f"; option contract at :{option_key_line}"
            if is_iso:
                source += f"; ISO element p:{element} in pml.xsd CT_SlideTransition"
            if key == "morph" and deck_morph_slides:
                source += f"; deck: {deck_morph_slides}/{(deck or {}).get('slide_count')} slides"
            entry: Dict[str, Any] = {
                "key": key,
                "gallery": gallery,
                "gallery_zh": {"subtle": "细微", "exciting": "华丽", "dynamic_content": "动态内容"}[gallery],
                "gallery_order": order,
                "namespace": prefix,
                "namespace_uri": namespace,
                "spd": "med",
                "element": element,
                "attrs": attrs,
                "name_en": info["name"],
                "name_zh": _ZH_PRESET.get(key),
                "name_zh_confidence": "inferred" if key in _ZH_PRESET else None,
                "name_zh_source": "PowerPoint zh-CN UI (knowledge; no machine-readable local source)" if key in _ZH_PRESET else None,
                "is_iso": is_iso,
                "iso_element": f"p:{element}" if is_iso else None,
                "iso_elements_reachable": iso_elements,
                "requires_mc_alternatecontent": prefix != "p",
                "fallback": fallback,
                "fallback_element": "p:fade" if prefix != "p" else None,
                "default_duration": default_duration,
                "default_duration_source": (
                    f"pptx_transitions.py:{_find_line(text, 'DEFAULT_TRANSITION_DURATION = ')} "
                    f"(DEFAULT_TRANSITION_DURATION = {default_duration})"
                ),
                "effect_options": option_contract,
                "option_variants": variants,
                "xml_skeleton": skeleton,
                "xml_root": "transition" if prefix == "p" else "AlternateContent",
                "xml_namespace": namespace if prefix == "p" else MC_NS,
                "observable": _transition_observable(key, info["name"], _ZH_PRESET.get(key)),
                "observable_confidence": "inferred",
                "source": source,
                "confidence": "verified",
                "field_confidence": {
                    "gallery": "verified",
                    "namespace": "verified",
                    "element": "verified",
                    "attrs": "verified",
                    "effect_options": "verified",
                    "xml_skeleton": "verified",
                    "default_duration": "verified",
                    "name_zh": "inferred" if key in _ZH_PRESET else None,
                    "observable": "inferred",
                },
            }
            entry["option_encoding"] = _option_encoding(tr, key)
            conformance = _deck_conformance(deck, key, element, prefix, namespace, attrs, fallback)
            if conformance:
                entry["deck_conformance"] = conformance
            if key in _TRANSITION_NOTE:
                entry["note"] = _TRANSITION_NOTE[key]
            if key == "morph" and deck_attrs:
                entry["observed_duration_ms"] = 700
                entry["observed_duration_source"] = (
                    "deck slide21.xml: <p:transition spd=\"med\" xmlns:p14=\"...\" p14:dur=\"700\">"
                )
            records.append(entry)

    by_gallery = {g: sum(1 for r in records if r["gallery"] == g) for g in tr.TRANSITION_CATEGORIES}
    by_namespace: Dict[str, int] = {}
    for record in records:
        by_namespace[record["namespace"]] = by_namespace.get(record["namespace"], 0) + 1
    reachable = sorted({e for elements in iso_reachable.values() for e in elements})
    unreachable = [e for e in ISO_TRANSITION_ELEMENTS if e not in reachable]

    doc = {
        "schema_version": 1,
        "title": "acadeck OOXML slide-transition vocabulary (PowerPoint gallery)",
        "what_this_is": (
            "All 48 PowerPoint gallery transitions with the exact element/namespace/attributes each "
            "one needs, plus the ISO coverage statement: only 21 of them live in ISO/IEC 29500 "
            "CT_SlideTransition, the rest are p14/p15/p159 extensions."
        ),
        "generated_by": "skills/acadeck/scripts/build_vocab.py",
        "generated_from": {
            "registry": f"{src / 'pptx_transitions.py'}:{specs_line} (_TRANSITION_SPECS)",
            "gallery": f"{src / 'pptx_transitions.py'}:{gallery_line} (_TRANSITION_KEYS_BY_CATEGORY)",
            "option_contract": f"{src / 'pptx_transitions.py'}:{options_line} (_TRANSITION_EFFECT_OPTIONS)",
            "registry_build": f"{src / 'pptx_transitions.py'}:{native_line} (NATIVE_TRANSITIONS + 48-row guard)",
            "deck": (deck or {}).get("path"),
        },
        "counts": {
            "total": len(records),
            "by_gallery": by_gallery,
            "by_namespace": dict(sorted(by_namespace.items())),
            "iso_standard": sum(1 for r in records if r["is_iso"]),
            "extension": sum(1 for r in records if not r["is_iso"]),
            "with_name_zh": sum(1 for r in records if r["name_zh"]),
        },
        "confidence_policy": {
            "record_level": (
                "'verified' = gallery membership, namespace, element, attributes and option contract "
                "all come from pptx_transitions.py; xml_skeleton is generated from the same "
                "_effect_spec() call the writer uses."
            ),
            "field_level": "name_zh is 'inferred' (or null); observable is 'inferred'.",
            "default_duration": (
                "default_duration is the generator default (0.4 s) from DEFAULT_TRANSITION_DURATION, "
                "not a PowerPoint per-effect value. PowerPoint itself writes the duration as "
                "p14:dur in ms when the user changes it (observed: 700 on deck slide21)."
            ),
        },
        "iso_standard": {
            "spec": "ISO/IEC 29500-4:2016 pml.xsd CT_SlideTransition (choice of 21 elements)",
            "element_count": len(ISO_TRANSITION_ELEMENTS),
            "elements": list(ISO_TRANSITION_ELEMENTS),
            "gallery_keys_using_iso_element": [r["key"] for r in records if r["is_iso"]],
            "elements_reachable_from_gallery": reachable,
            "elements_not_reachable_from_gallery": unreachable,
            "note": (
                "circle/diamond/plus are reached through shape's effect_options.shape, wheel and "
                "wedge through clock's effect_options.style; p:strips and p:newsflash are not "
                "produced by any gallery key (legacy inputs 'strips' and 'newsflash' normalize to "
                "wipe and p14:flash)."
            ),
        },
        "option_encoding_conventions": {
            "statement": (
                "No transition in the gallery encodes direction as a number. Direction/"
                "orientation/style options serialize as ISO/extension token attributes "
                "(dir=r|u|d|l|lu|ru|ld|rd, dir=vert for orientation, prst=..., invX=1); "
                'booleans serialize as attribute="1" or as the attribute being absent. '
                "The only numeric option values anywhere in this file are p:wheel/@spokes "
                "(integer spoke count) and the p14:dur duration in milliseconds."
            ),
            "null_means_removed": (
                "In option_encoding.values a null attribute value means the attribute is omitted and "
                "the pml.xsd default applies: CT_SideDirectionTransition/@dir defaults to 'l' "
                "(p:push, p:wipe), CT_CornerDirectionTransition/@dir to 'lu' (p:cover, p:pull), "
                "CT_InOutTransition/@dir to 'out' (p:zoom), CT_OrientationTransition/@dir to 'horz' "
                "(p:blinds, p:checker, p:comb, p:randomBar), CT_SplitTransition/@orient to 'horz' and "
                "@dir to 'out'. That is why 'left'/'vertical'/'horizontal' appear as null."
            ),
            "morph_special_case": (
                "The authoring option is called morph_by (values object/word/character) but "
                "the wire attribute is p159:morph/@option (byObject/byWord/byChar). Never "
                "write morph_by=... into XML."
            ),
        },
        "skeleton_convention": (
            "xml_skeleton is a standalone fragment. Direct ISO effects are one p:transition with "
            'spd="med" and a single element child. Extension effects are wrapped in '
            "mc:AlternateContent/mc:Choice[Requires=<prefix>] with a p:fade mc:Fallback, which is "
            "exactly how PowerPoint writes them when the slide must stay readable in older clients."
        ),
        "deck_evidence": deck,
        "compatibility_aliases": {
            alias: {
                "canonical": canonical,
                "implied_effect_options": tr.TRANSITION_ALIAS_OPTIONS.get(alias, {}),
            }
            for alias, canonical in sorted(tr.TRANSITION_ALIASES.items())
        },
        "transitions": records,
    }
    return doc


def _transition_variants(tr: Any, key: str) -> List[Dict[str, Any]]:
    """Every element/namespace reachable from one key through its Effect Options."""
    import itertools

    info = tr.NATIVE_TRANSITIONS[key]
    names = list(info["effectOptions"])
    combos: Iterable[Tuple[Any, ...]]
    if names:
        combos = itertools.product(*(list(info["effectOptions"][n]["values"]) for n in names))
    else:
        combos = [()]
    variants: List[Dict[str, Any]] = []
    seen = set()
    for combo in combos:
        options = dict(zip(names, combo))
        prefix, namespace, element, attrs, fallback = tr._effect_spec(key, options)
        signature = (prefix, element, tuple(sorted(attrs.items())), fallback)
        if signature in seen:
            continue
        seen.add(signature)
        variants.append(
            {
                "effect_options": options,
                "namespace": prefix,
                "element": element,
                "attrs": attrs,
                "fallback": fallback,
            }
        )
    return variants


def _option_encoding(tr: Any, key: str) -> Dict[str, Any]:
    """How every Effect Option of one transition lands in the XML.

    Direction-like options are *tokens*, never numbers -- the only numeric knobs
    in the whole gallery are p:wheel/@spokes and p14:dur.
    """
    info = tr.NATIVE_TRANSITIONS[key]
    out: Dict[str, Any] = {}
    for name, spec in info["effectOptions"].items():
        values: Dict[str, Any] = {}
        touched: List[str] = []
        for value, override in spec["values"].items():
            record: Dict[str, Any] = {}
            attrs = override.get("attrs", {})
            removed = list(override.get("remove_attrs", ()))
            for attribute, attribute_value in attrs.items():
                record[attribute] = attribute_value
                if attribute not in touched:
                    touched.append(attribute)
            for attribute in removed:
                record[attribute] = None
                if attribute not in touched:
                    touched.append(attribute)
            for field in ("element", "prefix", "fallback"):
                if field in override:
                    record[field] = override[field]
            values[str(value) if not isinstance(value, bool) else ("true" if value else "false")] = record
        out[name] = {
            "type": spec["type"],
            "default": spec["default"],
            "wire": "attribute",
            "wire_name": touched[0] if len(touched) == 1 else touched,
            "encoding": "token" if spec["type"] == "enum" else "boolean",
            "values": values,
        }
    return out


def _deck_conformance(deck: Optional[Dict[str, Any]], key: str, element: str, prefix: str,
                      namespace: str, attrs: Dict[str, Any], fallback: Optional[str]) -> Optional[Dict[str, Any]]:
    """Compare this record with the exact markup the reference deck uses."""
    if not deck:
        return None
    markup = (deck.get("transition_markup") or {})
    snippet = markup.get(element)
    if not snippet:
        return None
    # the deck snippet inherits xmlns:p from the p:sld root; make it standalone
    root = ET.fromstring(f'<deckmarkup xmlns:p="{PML_NS}">{snippet}</deckmarkup>')
    ac = root.find(f"{{{MC_NS}}}AlternateContent")
    if ac is None:
        return None
    choice = ac.find(f"{{{MC_NS}}}Choice")
    fallback_el = ac.find(f"{{{MC_NS}}}Fallback")
    observed_effect = None
    observed_attrs: Dict[str, Any] = {}
    observed_prefix = None
    if choice is not None:
        transition = choice.find(f"{{{PML_NS}}}transition")
        if transition is not None and len(transition):
            child = transition[0]
            observed_effect = child.tag.split("}")[-1]
            observed_attrs = dict(child.attrib)
            observed_prefix = PREFIX_BY_NS.get(child.tag.split("}")[0].lstrip("{"), None)
    observed_fallback = None
    if fallback_el is not None:
        transition = fallback_el.find(f"{{{PML_NS}}}transition")
        if transition is not None and len(transition):
            observed_fallback = transition[0].tag.split("}")[-1]
    return {
        "source": (deck.get("path") or "") + " (first slide using this effect)",
        "deck_markup": snippet,
        "wrapper_matches": "AlternateContent/Choice[Requires]/p:transition",
        "element_matches": observed_effect == element,
        "prefix_matches": observed_prefix == prefix,
        "attrs_match": observed_attrs == {k: str(v) for k, v in attrs.items()},
        "fallback_matches": observed_fallback == (fallback or None),
        "observed": {
            "prefix": observed_prefix,
            "element": observed_effect,
            "attrs": observed_attrs,
            "fallback_element": observed_fallback,
        },
    }


def _transition_skeleton(
    prefix: str,
    namespace: str,
    element: str,
    attrs: Dict[str, Any],
    fallback: Optional[str],
) -> str:
    effect = f"<{prefix}:{element}{_escape_attrs(attrs)}/>"
    if prefix == "p":
        return f'<p:transition xmlns:p="{PML_NS}" spd="med">{effect}</p:transition>'
    fallback_effect = f"<p:{fallback or 'fade'}/>"
    return (
        f'<mc:AlternateContent xmlns:mc="{MC_NS}">'
        f'<mc:Choice xmlns:{prefix}="{namespace}" Requires="{prefix}">'
        f'<p:transition xmlns:p="{PML_NS}" spd="med">{effect}</p:transition>'
        f"</mc:Choice>"
        f"<mc:Fallback>"
        f'<p:transition xmlns:p="{PML_NS}" spd="med">{fallback_effect}</p:transition>'
        f"</mc:Fallback>"
        f"</mc:AlternateContent>"
    )


def _transition_observable(key: str, name_en: str, name_zh: Optional[str]) -> str:
    label = name_zh or name_en
    table = {
        "morph": "上一页中同名对象平滑移动/变形到本页位置，其他元素交叉淡化。",
        "fade": "上一页整体淡出、本页整体淡入（可配置经黑场）。",
        "push": "本页像被推入一样从一侧滑入，上一页同步被推走。",
        "wipe": "本页沿一条直线边界擦入。",
        "split": "本页从中间向两侧分开展开。",
        "reveal": "本页从一侧被「揭开」，像掀开盖住画面的纸。",
        "cut": "本页瞬间切换，无过渡。",
        "random_bars": "以随机条带逐条替换画面。",
        "shape": "本页以圆形/菱形/十字形遮罩扩张显现。",
        "uncover": "上一页像被抽走一样向一侧移出，露出本页。",
        "cover": "本页像盖板一样从一侧盖住上一页。",
        "flash": "白闪一下完成切换。",
    }
    return table.get(key, f"「{label}」切换：{name_en} 的整页过渡效果。")
    # unreachable; kept for readability of the mapping above


# --------------------------------------------------------------------------
# filters
# --------------------------------------------------------------------------


def build_filters(
    presets_doc: Dict[str, Any],
    transitions_doc: Dict[str, Any],
    deck: Optional[Dict[str, Any]],
    src: Path,
) -> Dict[str, Any]:
    manifest_path = src / "pptx_animation_presets.json"
    manifest_text = manifest_path.read_text(encoding="utf-8")
    deck_filters = (deck or {}).get("filters", {})

    usage: Dict[str, List[str]] = {}
    attrs_by_filter: Dict[str, set] = {}
    prlst_by_filter: Dict[str, set] = {}
    for record in presets_doc["presets"]:
        for flt in record["filters"]:
            usage.setdefault(flt, []).append(record["key"])
            attrs_by_filter.setdefault(flt, set()).update(record["transition_attrs"])
            prlst_by_filter.setdefault(flt, set()).update(record["prlst"])
    for flt in deck_filters:
        usage.setdefault(flt, [])

    entries: List[Dict[str, Any]] = []
    for flt in sorted(usage):
        base, _, arg = flt.partition("(")
        arg = arg.rstrip(")") or None
        meta = _FILTER_SEMANTICS.get(base)
        from_source = [key for key in usage[flt] if key]
        deck_hits = deck_filters.get(flt, 0)
        confidence = "verified" if from_source else "inferred"
        source_bits = []
        if from_source:
            line = _find_line(manifest_text, f'"filter": "{flt}"')
            source_bits.append(
                f"pptx_animation_presets.json:{line} (first row carrying \"{flt}\"); used by "
                + ", ".join(sorted(from_source))
            )
        if deck_hits:
            source_bits.append(f"deck: {deck_hits} p:animEffect nodes")
        entry = {
            "filter": flt,
            "base": base,
            "arg": arg,
            "arg_zh": _FILTER_ARG_ZH.get(arg) if arg else None,
            "kind": meta[0] if meta else "mask",
            "semantics_zh": meta[1] if meta else f"{base} 滤镜（语义未在本地素材中出现，按族名推断）",
            "note": meta[2] if meta else "",
            "transition_attrs": sorted(attrs_by_filter.get(flt, set())),
            "prlst": sorted({p for p in prlst_by_filter.get(flt, set())}),
            "used_by": sorted(from_source),
            "used_by_count": len(from_source),
            "deck_hits": deck_hits,
            "in_ppt_master": bool(from_source),
            "in_reference_deck": bool(deck_hits),
            "source": "; ".join(source_bits) or "deck only",
            "confidence": confidence,
        }
        entries.append(entry)

    doc = {
        "schema_version": 1,
        "title": "p:animEffect@filter string vocabulary",
        "what_this_is": (
            "pml.xsd types p:animEffect@filter as xsd:string, so the spec says nothing about which "
            "strings PowerPoint accepts. This file is the observed vocabulary: base token, optional "
            "parenthesised argument, the presets that emit it, and what it looks like on playback."
        ),
        "generated_by": "skills/acadeck/scripts/build_vocab.py",
        "generated_from": {
            "preset_table": str(manifest_path),
            "deck": (deck or {}).get("path"),
        },
        "counts": {
            "total": len(entries),
            "from_ppt_master": sum(1 for e in entries if e["in_ppt_master"]),
            "deck_only": sum(1 for e in entries if not e["in_ppt_master"] and e["in_reference_deck"]),
            "bases": len({e["base"] for e in entries}),
        },
        "syntax": {
            "attribute": "p:animEffect/@filter",
            "schema_type": "xsd:string (pml.xsd CT_TLAnimateEffectBehavior) -> unconstrained, must be looked up",
            "grammar_observed": "<family>  |  <family>(<arg>)",
            "companion_attributes": {
                "transition": "in | out (p:animEffect@transition, default 'in'); entrance rows use in, exit rows use out",
                "prLst": "free-form property list string, e.g. \"opacity: 0.5\" on the image filter",
            },
            "arg_vocabulary": sorted({e["arg"] for e in entries if e["arg"]}),
        },
        "family_meanings": {
            "fade": "whole-object opacity fade",
            "wipe": "hard-edge directional wipe",
            "mask": "shape/pattern mask (blinds, checkerboard, circle, diamond, plus, box, randombar, barn, strips, wedge, wheel, dissolve)",
            "image": "full-image opacity transition used with prLst",
        },
        "deck_filters": deck_filters,
        "filters": entries,
    }
    return doc


# --------------------------------------------------------------------------
# io / cli
# --------------------------------------------------------------------------


def dump_json(doc: Dict[str, Any], path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    text = json.dumps(doc, ensure_ascii=False, indent=1, sort_keys=False)
    path.write_text(text + "\n", encoding="utf-8", newline="\n")


def build_all(src: Path, deck_dir: Path) -> Dict[Path, Dict[str, Any]]:
    modules = load_ppt_master(src)
    deck = scan_deck(deck_dir)
    presets = build_presets(modules, src, deck)
    transitions = build_transitions(modules, src, deck)
    filters = build_filters(presets, transitions, deck, src)
    return {
        DATA_DIR / "animation_presets.json": presets,
        DATA_DIR / "transitions.json": transitions,
        DATA_DIR / "filter_vocabulary.json": filters,
    }


def _diff(built: Any, stored: Any, path: str = "$") -> List[str]:
    """Structural diff used by --check; returns human-readable differences."""
    problems: List[str] = []
    if type(built) is not type(stored) and not (
        isinstance(built, (int, float)) and isinstance(stored, (int, float))
    ):
        return [f"{path}: type {type(stored).__name__} != {type(built).__name__}"]
    if isinstance(built, dict):
        for key in sorted(set(built) | set(stored)):
            if key not in stored:
                problems.append(f"{path}.{key}: missing on disk")
            elif key not in built:
                problems.append(f"{path}.{key}: stale on disk")
            else:
                problems.extend(_diff(built[key], stored[key], f"{path}.{key}"))
        return problems
    if isinstance(built, list):
        if len(built) != len(stored):
            problems.append(f"{path}: length {len(stored)} != {len(built)}")
        for index, (left, right) in enumerate(zip(built, stored)):
            problems.extend(_diff(left, right, f"{path}[{index}]"))
        return problems
    if built != stored:
        problems.append(f"{path}: {stored!r} != {built!r}")
    return problems


def main(argv: Optional[Sequence[str]] = None) -> int:
    parser = argparse.ArgumentParser(
        description="Regenerate / verify the acadeck animation vocabulary data set.",
    )
    parser.add_argument("--ppt-master", type=Path, default=DEFAULT_PPT_MASTER,
                        help=f"ppt-master scripts dir (default: {DEFAULT_PPT_MASTER})")
    parser.add_argument("--deck", type=Path, default=DEFAULT_DECK,
                        help=f"unpacked reference deck slides dir (default: {DEFAULT_DECK})")
    parser.add_argument("--check", action="store_true",
                        help="compare the JSON files on disk with the current source")
    parser.add_argument("--print-counts", action="store_true",
                        help="print table counts and exit")
    parser.add_argument("--quiet", action="store_true", help="only print the verdict line")
    parser.add_argument("--out-dir", type=Path, default=DATA_DIR,
                        help=f"where the JSON files live (default: {DATA_DIR})")
    args = parser.parse_args(argv)

    docs = build_all(args.ppt_master, args.deck)
    if args.out_dir != DATA_DIR:
        docs = {args.out_dir / path.name: doc for path, doc in docs.items()}

    presets = next(iter(docs.values()))
    transitions = list(docs.values())[1]
    filters = list(docs.values())[2]

    if args.print_counts:
        print(f"presets      total={presets['counts']['total']} "
              f"entrance={presets['counts']['entrance']} emphasis={presets['counts']['emphasis']} "
              f"path={presets['counts']['path']} exit={presets['counts']['exit']} "
              f"name_zh={presets['counts']['with_name_zh']}")
        print(f"transitions  total={transitions['counts']['total']} "
              f"gallery={transitions['counts']['by_gallery']} "
              f"ns={transitions['counts']['by_namespace']} "
              f"iso={transitions['counts']['iso_standard']} "
              f"name_zh={transitions['counts']['with_name_zh']}")
        print(f"filters      total={filters['counts']['total']} "
              f"from_ppt_master={filters['counts']['from_ppt_master']} "
              f"deck_only={filters['counts']['deck_only']} bases={filters['counts']['bases']}")
        return 0

    if not args.check:
        for path, doc in docs.items():
            dump_json(doc, path)
            print(f"wrote {path}")
        print(
            f"[build_vocab] presets={presets['counts']['total']} "
            f"transitions={transitions['counts']['total']} "
            f"filters={filters['counts']['total']}"
        )
        return 0

    failures = 0
    for path, doc in docs.items():
        if not path.is_file():
            print(f"MISSING  {path}")
            failures += 1
            continue
        stored = json.loads(path.read_text(encoding="utf-8"))
        problems = _diff(doc, stored)
        if problems:
            failures += 1
            print(f"DRIFT    {path.name}: {len(problems)} difference(s)")
            if not args.quiet:
                for problem in problems[:20]:
                    print(f"           {problem}")
                if len(problems) > 20:
                    print(f"           ... {len(problems) - 20} more")
        else:
            print(f"IN SYNC  {path.name}")

    print(
        f"[build_vocab --check] presets={presets['counts']['total']} "
        f"transitions={transitions['counts']['total']} filters={filters['counts']['total']} "
        f"-> {'OK' if failures == 0 else str(failures) + ' file(s) out of sync'}"
    )
    return 0 if failures == 0 else 1


if __name__ == "__main__":
    raise SystemExit(main())
