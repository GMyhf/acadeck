#!/usr/bin/env python
"""Generate the figures used by the skill's own documents.

Why this exists
---------------
Every reference document was pure prose. A zero-context agent reading
"竖直的盘、两侧夹着" had to imagine it -- and drew a big circle with one roller
underneath instead. Text alone is ambiguous for anything spatial: mechanism
geometry, the 12-column layout, how Morph pairs by name, what "bars grow" means.

So the figures are **built by a script**, not pasted in: they can be regenerated
whenever the design changes, and `check_docs.py` verifies every image link
resolves. Run:

    python make_figures.py           # writes assets/figures/*.png
    python make_figures.py --list    # what it would write
"""
from __future__ import annotations

import argparse
import os
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))

FIG_DIR = HERE.parent / "assets" / "figures"

INK = 0x101010
MUTED = 0x5C5C5C
ACCENT = 0x123A63
EXP = 0xA63A12
PALE = 0xEDF1F6
PAPER = 0xFFFFFF
CN, EN = "微软雅黑", "Arial"

W, H = 960.0, 540.0


def ole(rgb: int) -> int:
    r, g, b = (rgb >> 16) & 0xFF, (rgb >> 8) & 0xFF, rgb & 0xFF
    return (b << 16) | (g << 8) | r


def txt(drv, sl, name, x, y, w, h, s, *, size, rgb=INK, bold=False, align=1):
    box = drv.add_textbox(sl, x, y, w, h, text=s, size=size, cn_font=CN,
                          en_font=EN, rgb=ole(rgb), bold=bold, autofit=False,
                          name=name)
    try:
        box.TextFrame.TextRange.ParagraphFormat.Alignment = align
        box.TextFrame.VerticalAnchor = 3
    except Exception:                        # noqa: BLE001
        pass
    return box


def shp(drv, sl, name, x, y, w, h, *, kind=9, fill=None, line=None, weight=2.0,
        rotation=None):
    s = drv.add_shape(sl, kind, x, y, w, h,
                      fill_rgb=ole(fill) if fill is not None else None,
                      line_rgb=ole(line) if line is not None else None,
                      line_visible=line is not None)
    s.Name = name
    if line is not None and weight:
        s.Line.Weight = weight
    if rotation is not None:
        s.Rotation = rotation
    return s


def arrow(drv, sl, name, x1, y1, x2, y2, *, rgb=ACCENT, weight=2.0, head=True):
    ln = sl.Shapes.AddLine(x1, y1, x2, y2)
    ln.Line.ForeColor.RGB = ole(rgb)
    ln.Line.Weight = weight
    if head:
        ln.Line.EndArrowheadStyle = 3
    ln.Name = name
    return ln


def caption(drv, sl, name, x, y, w, s, *, size=13, rgb=MUTED, align=1):
    return txt(drv, sl, name, x, y, w, 20, s, size=size, rgb=rgb, align=align)


# --------------------------------------------------------------- figures
def fig_apparatus(drv, pres, *, correct: bool):
    """竖直盘 + 两侧夹持（正确） vs 大圆 + 下方一滚轮（错误示范）。"""
    sl = drv.add_slide(pres)
    txt(drv, sl, "fig-title", 56, 28, 848, 40,
        "机构关系：竖直盘，两侧夹持" if correct else "这不是本机构",
        size=26, bold=True, rgb=INK if correct else EXP)

    cy = 300.0
    cx = 380.0
    if correct:
        # 盘画成"椭圆"：透视下立着的圆盘就是扁的；正圆会被读成平放在桌面上
        disc = shp(drv, sl, "fig-disc", cx - 78, cy - 124, 156, 248,
                   fill=PAPER, line=ACCENT, weight=3.0)
        # 短轴：横穿盘心的一条粗线，表示"轴是水平的、盘面是竖直的"
        arrow(drv, sl, "fig-axle", cx - 108, cy, cx + 108, cy, rgb=ACCENT,
              weight=5.0, head=False)
        # 地面/基准台
        shp(drv, sl, "fig-ground", cx - 250, cy + 132, 500, 4, kind=1,
            fill=0xD8DEE6, line=None)
        # 左右两个驱动轮，夹住盘缘
        shp(drv, sl, "fig-wheel-l", cx - 196, cy - 40, 84, 84,
            fill=ACCENT, line=ACCENT, weight=1.0)
        shp(drv, sl, "fig-wheel-r", cx + 112, cy - 40, 84, 84,
            fill=ACCENT, line=ACCENT, weight=1.0)
        # 预压：两侧轮沿法向压住盘缘
        arrow(drv, sl, "fig-pre-l", cx - 220, cy + 58, cx - 146, cy + 58)
        arrow(drv, sl, "fig-pre-r", cx + 220, cy + 58, cx + 146, cy + 58)
        # 向上驱动
        arrow(drv, sl, "fig-up", cx, cy + 128, cx, cy + 26, weight=3.0)
        caption(drv, sl, "fig-cap-up", cx - 30, cy + 146, 120, "向上驱动", size=13)
        # 转动方向（绕水平轴）
        arrow(drv, sl, "fig-rot", cx + 122, cy - 92, cx + 74, cy - 112, rgb=EXP)
        caption(drv, sl, "fig-lab-l", cx - 300, cy - 12, 100, "驱动轮", align=3)
        caption(drv, sl, "fig-lab-r", cx + 206, cy - 12, 100, "驱动轮")
        caption(drv, sl, "fig-lab-d", cx - 40, cy - 166, 160, "盘（竖直立着）",
                align=2)
        caption(drv, sl, "fig-cap-pre", 56, 470, 700,
                "椭圆 = 透视下立着的盘；粗线 = 水平轴；两侧轮沿法向压住盘缘。"
                "预压不足则脱开，过大则压死。", size=13)
    else:
        # 我最初画错的版本：一个大圆，下面一个小圆"托着"
        shp(drv, sl, "fig-disc", cx - 140, cy - 170, 280, 280, fill=PAPER,
            line=EXP, weight=3.0)
        shp(drv, sl, "fig-wheel", cx - 46, cy + 76, 92, 92, fill=EXP, line=EXP)
        arrow(drv, sl, "fig-up", cx, cy + 190, cx, cy + 96, rgb=EXP, weight=3.0)
        caption(drv, sl, "fig-why1", 620, 150, 300,
                "错在关系，不在坐标：", size=15, rgb=EXP)
        caption(drv, sl, "fig-why2", 620, 182, 300,
                "① 盘没有「立着」的中线与轴线", size=13, rgb=INK)
        caption(drv, sl, "fig-why3", 620, 210, 300,
                "② 只有一个轮，且从下方托，不是两侧夹", size=13, rgb=INK)
        caption(drv, sl, "fig-why4", 620, 238, 300,
                "③ 没有预压的法向箭头", size=13, rgb=INK)
        caption(drv, sl, "fig-cap", 56, 470, 640,
                "画之前先答三问：谁夹谁？谁驱动谁？运动朝哪？", size=13, rgb=EXP)
    return sl


def fig_layout(drv, pres):
    """版心、标题轨道、12 栏网格与安全边距的标注图。"""
    sl = drv.add_slide(pres)
    txt(drv, sl, "fig-title", 40, 18, 880, 34,
        "版式基准：边距 56pt · 标题轨道 86pt · 内容宽 848pt",
        size=20, bold=True)
    # 画布
    shp(drv, sl, "fig-canvas", 40, 60, 880, 465, kind=1, fill=PALE, line=MUTED,
        weight=1.0)
    # 内容区
    shp(drv, sl, "fig-frame", 56, 74, 848, 435, kind=1, fill=PAPER, line=ACCENT,
        weight=1.5)
    # 标题轨道
    arrow(drv, sl, "fig-rail", 56, 96, 300, 96, rgb=ACCENT, head=False, weight=2.5)
    caption(drv, sl, "fig-lab-rail", 56, 100, 260, "标题基线 · 30pt bold", size=12)
    # 12 栏
    for i in range(12):
        x = 56 + i * (848 / 12)
        shp(drv, sl, f"fig-col-{i}", x + 2, 140, 848 / 12 - 4, 300, kind=1,
            fill=0xE6EBF1 if i % 2 == 0 else 0xF4F6F9, line=None)
    caption(drv, sl, "fig-lab-cols", 56, 444, 400,
            "12 栏网格：每栏 70.7pt，栏间距靠内缩 2pt 表达", size=12)
    # 边距标注
    arrow(drv, sl, "fig-margin", 20, 74, 56, 74, head=False)
    caption(drv, sl, "fig-lab-margin", 4, 40, 120, "56pt", size=12, align=2)
    caption(drv, sl, "fig-lab-safe", 620, 516, 280,
            "下边距同样 56pt：页码放在其内侧", size=12, align=3)
    return sl


def fig_morph(drv, pres):
    """两页同名对象：Morph 配对成立 vs 名字不同：不配对。"""
    sl = drv.add_slide(pres)
    txt(drv, sl, "fig-title", 40, 18, 880, 34,
        "Morph 只认名字：同名才配对，与形状是否相同无关", size=20, bold=True)

    def page(x0: float, same_name: bool, label: str, tone: int):
        shp(drv, sl, f"fig-plate-{label}", x0, 74, 400, 300, kind=1, fill=PAPER,
            line=MUTED, weight=1.0)
        caption(drv, sl, f"fig-lab-{label}", x0 + 12, 80, 380, label, size=13,
                rgb=tone)
        # 页 1：圆
        shp(drv, sl, f"fig-a-{label}", x0 + 40, 150, 110, 110, fill=PAPER,
            line=ACCENT, weight=2.5)
        # 页 2：方（同名则配对，异名则不配对）
        shp(drv, sl, f"fig-b-{label}", x0 + 230, 178, 120, 96, kind=1,
            fill=PALE, line=tone, weight=2.5)
        nm1 = "!!k-x" if same_name else "椭圆 5"
        nm2 = "!!k-x" if same_name else "矩形 7"
        caption(drv, sl, f"fig-n1-{label}", x0 + 30, 272, 160, f"名：{nm1}",
                size=12, rgb=tone)
        caption(drv, sl, f"fig-n2-{label}", x0 + 216, 282, 160, f"名：{nm2}",
                size=12, rgb=tone)

    page(40, True, "同名 → 配对：圆可以变成方", ACCENT)
    page(500, False, "异名 → 不配对：只能淡入淡出", EXP)
    caption(drv, sl, "fig-foot", 40, 396, 860,
            "推论：想让两个东西「连续」，给它们同一个语义名；不想，就别用 !!k- 前缀。",
            size=13, rgb=INK)
    return sl


def fig_wipe(drv, pres):
    """柱状图逐根生长：四帧。"""
    sl = drv.add_slide(pres)
    txt(drv, sl, "fig-title", 40, 18, 880, 34,
        "wipe(up) 逐根生长：柱子从基线长出来，读作「数据在长」", size=20,
        bold=True)
    heights = [0.25, 0.5, 0.75, 1.0]
    for k, frac in enumerate(heights):
        x0 = 40 + k * 222
        shp(drv, sl, f"fig-panel-{k}", x0, 80, 206, 300, kind=1, fill=PAPER,
            line=MUTED, weight=1.0)
        base_y = 340.0
        for i, full in enumerate((150, 96, 44)):
            h = full * frac
            shp(drv, sl, f"fig-bar-{k}-{i}", x0 + 22 + i * 58, base_y - h, 38, h,
                kind=1, fill=ACCENT, line=None)
        arrow(drv, sl, f"fig-axis-{k}", x0 + 14, base_y, x0 + 192, base_y,
              rgb=MUTED, head=False, weight=1.5)
        caption(drv, sl, f"fig-t-{k}", x0 + 60, 350, 90,
                f"t = {int(frac * 100)}%", size=12, align=2)
    caption(drv, sl, "fig-foot", 40, 400, 860,
            "实现：ops.bar_row(...) + ops.reveal_bars(...)；方向 1=上（实测 1/2/3/4 = 上右下左）。",
            size=13, rgb=INK)
    return sl


FIGURES = [
    ("apparatus-correct.png", lambda d, p: fig_apparatus(d, p, correct=True)),
    ("apparatus-wrong.png", lambda d, p: fig_apparatus(d, p, correct=False)),
    ("layout-baseline.png", fig_layout),
    ("morph-pairing.png", fig_morph),
    ("wipe-up-bars.png", fig_wipe),
]


def main(argv: list[str] | None = None) -> int:
    for stream in (sys.stdout, sys.stderr):
        enc = (getattr(stream, "encoding", "") or "").lower().replace("-", "")
        if enc != "utf8":
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")  # type: ignore[union-attr]
            except (AttributeError, ValueError):
                pass

    ap = argparse.ArgumentParser(description="Build the skill's figures.")
    ap.add_argument("--list", action="store_true")
    ap.add_argument("--out", default=str(FIG_DIR))
    args = ap.parse_args(argv)

    if args.list:
        for name, _ in FIGURES:
            print(f"{Path(args.out) / name}")
        return 0

    from ppt_driver import PowerPointDriver, SaveFormat

    out = Path(args.out)
    out.mkdir(parents=True, exist_ok=True)
    tmp = out / "_figures.pptx"

    with PowerPointDriver() as drv:
        pres = drv.new_presentation(13.333, 7.5)
        for _name, fn in FIGURES:
            fn(drv, pres)
        drv.save(pres, str(tmp), SaveFormat.PPTX)
        n = int(pres.Slides.Count)
        tmp_png = out / "_png"
        tmp_png.mkdir(exist_ok=True)
        pres.Export(str(tmp_png), "PNG", 1600, 900)
        drv.close(pres)

    produced = []
    for idx, (name, _fn) in enumerate(FIGURES, start=1):
        src = None
        for cand in tmp_png.glob(f"*{idx}.PNG"):
            src = cand
            break
        if src is None:
            for cand in tmp_png.glob("*.PNG"):
                if cand.stem.endswith(str(idx)):
                    src = cand
                    break
        if src is None:
            print(f"MISSING: no export for slide {idx}", file=sys.stderr)
            continue
        dst = out / name
        dst.write_bytes(src.read_bytes())
        produced.append(dst)
        print(f"  {name}  ({dst.stat().st_size / 1024:.0f} KB)")

    for leftover in (tmp, ):
        try:
            leftover.unlink()
        except OSError:
            pass
    print(f"{len(produced)} figure(s) in {out}")
    return 0 if produced else 1


if __name__ == "__main__":
    raise SystemExit(main())
