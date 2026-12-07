#!/usr/bin/env python
"""Build the good/bad example library used by the visual-review subagent.

A reviewer that is only told "be critical" produces taste advice. A reviewer
shown **pairs** -- the same page twice, once acceptable and once broken -- can
name the defect and point at it. So each example here is a deliberate contrast:

    good-type-scale   vs  bad-type-scale      (36/32 near-duplicate)
    good-math         vs  bad-math            (OMML vs characters)
    good-density      vs  bad-density         (even 3x3 vs top-left clump)
    bad-small-grey                            (14pt grey body)
    bad-double-number                         (field + typed folio)
    good-chart-build  vs  bad-chart-static    (axis->bars vs all at once)

Run:
    python make_review_examples.py                 # writes assets/review/*.png
    python make_review_examples.py --list
    python make_review_examples.py --verify        # only check they exist
"""
from __future__ import annotations

import argparse
import os
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))

from make_figures import (ACCENT, CN, EN, EXP, INK, MUTED, PALE, PAPER,  # noqa: E402
                          arrow, caption, ole, shp, txt)

OUT_DIR = HERE.parent / "assets" / "review"

INK2 = 0x101010
W, H = 960.0, 540.0


def _frame(drv, sl, label: str, verdict: str) -> None:
    """Top ribbon: what this example demonstrates and whether it is good/bad."""
    tone = ACCENT if verdict == "good" else EXP
    txt(drv, sl, "ex-label", 40, 18, 700, 30, label, size=18, bold=True, rgb=tone)
    tag = "✓ 可以这样" if verdict == "good" else "✗ 不要这样"
    txt(drv, sl, "ex-tag", 760, 18, 160, 30, tag, size=15, bold=True, rgb=tone,
        align=3)
    note = ("说明：见 references/21-visual-review-subagent.md"
            if verdict == "good" else "说明：这条是反例，评审时按同名规则判罚")
    caption(drv, sl, "ex-note", 40, 505, 700, note, size=11, rgb=MUTED)


# ---------------------------------------------------------------- examples
def good_type_scale(drv, pres):
    sl = drv.add_slide(pres)
    _frame(drv, sl, "字号阶梯：1.5× 跳档，四级清清楚楚", "good")
    txt(drv, sl, "t", 56, 90, 640, 44, "预压决定运动是否平稳", size=30, bold=True,
        rgb=INK2)
    txt(drv, sl, "c", 56, 150, 640, 30, "轮速越高，预压窗口越窄。", size=20,
        rgb=ACCENT, bold=True)
    txt(drv, sl, "b", 56, 200, 620, 90,
        "驱动轮把盘缘往上顶，接触点一旦瞬时脱开，盘就被弹起；"
        "预压越大越不容易脱开，但阻力上升会拖慢转速。", size=18, rgb=INK2)
    caption(drv, sl, "cap", 56, 310, 620, "图注：三档工况由第 5 页表格给出。", size=12,
            rgb=MUTED)
    return sl


def bad_type_scale(drv, pres):
    sl = drv.add_slide(pres)
    _frame(drv, sl, "字号阶梯：36 与 32 只差 1.12 倍，读不出层级", "bad")
    txt(drv, sl, "t", 56, 88, 640, 50, "预压决定运动是否平稳", size=36, bold=True,
        rgb=INK2)
    txt(drv, sl, "c", 56, 146, 640, 36, "轮速越高，预压窗口越窄。", size=32,
        rgb=ACCENT, bold=True)
    txt(drv, sl, "b", 56, 196, 620, 96,
        "驱动轮把盘缘往上顶，接触点一旦瞬时脱开，盘就被弹起；"
        "预压越大越不容易脱开，但阻力上升会拖慢转速。", size=22, rgb=INK2)
    txt(drv, sl, "b2", 56, 300, 620, 40, "这一行是 14pt，和上面 22pt 又混在一起。",
        size=14, rgb=INK2)
    arrow(drv, sl, "a1", 720, 160, 700, 132, rgb=EXP)
    caption(drv, sl, "why", 700, 168, 220, "两行标题几乎一样大", size=12, rgb=EXP)
    return sl


def good_math(drv, pres):
    sl = drv.add_slide(pres)
    _frame(drv, sl, "公式：原生 OMML，字号与正文同阶，可编辑", "good")
    txt(drv, sl, "seed", 80, 120, 760, 90, "{{EQ_GOOD}}", size=30)
    txt(drv, sl, "body", 80, 250, 780, 80,
        "精确周期由第一类完全椭圆积分给出；小角极限退化为 T = 2π√(L/g)。",
        size=18, rgb=INK2)
    caption(drv, sl, "cap", 80, 350, 700,
            "公式是对象，不是文字：可以双击编辑、可以跟随字号缩放。", size=12, rgb=MUTED)
    return sl


def bad_math(drv, pres):
    sl = drv.add_slide(pres)
    _frame(drv, sl, "公式：用字符拼（θ₀、√、²），投影下会掉行", "bad")
    txt(drv, sl, "eq1", 80, 120, 760, 40, "T₀ = 2π√(L/g)", size=30, rgb=INK2)
    txt(drv, sl, "eq2", 80, 170, 760, 40, "T ≈ T₀(1 + θ₀²/16 + 11θ₀⁴/3072)",
        size=30, rgb=INK2)
    txt(drv, sl, "body", 80, 250, 780, 80,
        "同一页里两个式子，一个下标用字符、一个用公式，基线永远对不齐。",
        size=18, rgb=INK2)
    arrow(drv, sl, "a1", 430, 210, 400, 200, rgb=EXP)
    caption(drv, sl, "why", 440, 214, 300, "上下标是字符，不是数学对象", size=12,
            rgb=EXP)
    return sl


def good_density(drv, pres):
    sl = drv.add_slide(pres)
    _frame(drv, sl, "信息分布：三栏铺满，左右上下都有落点", "good")
    for i, (h, lines) in enumerate([
            ("现象", "三档轮速下\n跳动幅值不同"),
            ("机制", "预压不足脱开\n过大则压死"),
            ("判据", "跳动 ≤10%\n同轴 ≤0.1 mm")]):
        x = 56 + i * 288
        shp(drv, sl, f"card{i}", x, 96, 264, 200, kind=5, fill=PALE, line=ACCENT,
            weight=1.0)
        txt(drv, sl, f"h{i}", x + 20, 116, 224, 30, h, size=18, bold=True, rgb=ACCENT)
        txt(drv, sl, f"b{i}", x + 20, 156, 224, 110, lines, size=16, rgb=INK2)
    txt(drv, sl, "foot", 56, 316, 848, 30, "三块同高同宽、左对齐同一条基线。",
        size=16, rgb=MUTED)
    return sl


def bad_density(drv, pres):
    sl = drv.add_slide(pres)
    _frame(drv, sl, "信息分布：全挤在左上角，右下大片死白", "bad")
    txt(drv, sl, "t", 56, 90, 420, 40, "现象与机制", size=30, bold=True, rgb=INK2)
    txt(drv, sl, "b", 56, 140, 360, 150,
        "三档轮速下跳动幅值不同；\n预压不足会脱开，过大则压死；\n"
        "判据是跳动 ≤10%、同轴 ≤0.1 mm。", size=18, rgb=INK2)
    shp(drv, sl, "dead", 520, 300, 384, 180, kind=1, fill=None, line=0xD0D0D0,
        weight=1.0)
    caption(drv, sl, "why", 540, 380, 340, "右下 2/3 完全空着（评审：uneven-layout）",
            size=12, rgb=EXP)
    return sl


def bad_small_grey(drv, pres):
    sl = drv.add_slide(pres)
    _frame(drv, sl, "小字：14pt 灰，投影下看不清", "bad")
    txt(drv, sl, "t", 56, 90, 700, 40, "判据与测量", size=30, bold=True, rgb=INK2)
    txt(drv, sl, "b", 56, 150, 700, 80,
        "同工况重复 5 次，取极差作为跳动幅值；同轴度用百分表打盘心与轮心。",
        size=18, rgb=INK2)
    txt(drv, sl, "grey", 56, 250, 760, 120,
        "注：以上测量在 3 档轮速下各做一轮，环境温度 22±2 ℃，"
        "每组之间间隔 10 分钟让轮面回温。", size=14, rgb=0x575757)
    arrow(drv, sl, "a1", 300, 244, 280, 226, rgb=EXP)
    caption(drv, sl, "why", 310, 248, 320, "14pt 灰字：投到墙上基本糊掉", size=12,
            rgb=EXP)
    return sl


def bad_double_number(drv, pres):
    sl = drv.add_slide(pres)
    _frame(drv, sl, "页码：域和手打数字同时出现", "bad")
    txt(drv, sl, "t", 56, 90, 700, 40, "小结", size=30, bold=True, rgb=INK2)
    txt(drv, sl, "b", 56, 150, 700, 60, "预压不是越大越好，存在一条窄带。", size=18,
        rgb=INK2)
    txt(drv, sl, "typed", 880, 26, 40, 24, "07", size=14, rgb=MUTED, align=3)
    txt(drv, sl, "typed2", 880, 500, 40, 24, "7", size=14, rgb=MUTED, align=3)
    caption(drv, sl, "why", 520, 460, 340, "页面上有两个数字，删页后至少错一个",
            size=12, rgb=EXP)
    return sl


def good_chart_build(drv, pres):
    """Three frames of the same chart: axis -> half bars -> full bars."""
    sl = drv.add_slide(pres)
    _frame(drv, sl, "数据页：先出轴、再逐根长（三帧示意）", "good")
    for k, frac in enumerate((0.0, 0.55, 1.0)):
        x0 = 40 + k * 296
        shp(drv, sl, f"panel{k}", x0, 90, 280, 260, kind=1, fill=PAPER, line=0xD8DEE6,
            weight=1.0)
        base = 320.0
        arrow(drv, sl, f"ax{k}", x0 + 24, base, x0 + 256, base, rgb=MUTED, head=False,
              weight=1.5)
        for i, full in enumerate((150, 96, 44)):
            h = full * frac
            if h <= 0:
                continue
            shp(drv, sl, f"b{k}-{i}", x0 + 46 + i * 66, base - h, 40, h, kind=1,
                fill=ACCENT, line=None)
        cap = {0: "① 只有轴", 1: "② 长到一半", 2: "③ 全部到位"}[k]
        caption(drv, sl, f"c{k}", x0 + 20, 332, 240, cap, size=13, rgb=MUTED)
    caption(drv, sl, "why", 40, 386, 700,
            "操作：ops.reveal_chart(chart) —— 轴线淡入后逐根 wipe(up)，不是整张图一次出现。",
            size=13, rgb=INK2)
    return sl



def good_numbers(drv, pres):
    sl = drv.add_slide(pres)
    _frame(drv, sl, "数值：同一列小数位统一，纵向能对齐着读", "good")
    rows = [("5°", "0.048 %", "0.7 分钟"), ("10°", "0.191 %", "2.7 分钟"),
            ("20°", "0.767 %", "11.0 分钟"), ("30°", "1.741 %", "25.1 分钟")]
    for i, (a, b, c) in enumerate(rows):
        y = 110 + i * 44
        txt(drv, sl, f"a{i}", 80, y, 120, 30, a, size=18, rgb=INK2)
        txt(drv, sl, f"b{i}", 220, y, 200, 30, b, size=18, rgb=INK2)
        txt(drv, sl, f"c{i}", 440, y, 220, 30, c, size=18, rgb=INK2)
    caption(drv, sl, "why", 80, 320, 700,
            "第三列统一保留 1 位小数：11.0 而不是 11——同一列不统一，纵向扫会读错量级。",
            size=13, rgb=INK2)
    return sl


def bad_numbers(drv, pres):
    sl = drv.add_slide(pres)
    _frame(drv, sl, "数值：同列小数位不一致（0.7 / 2.7 / 6.2 / 11 / 25.1）", "bad")
    rows = [("5°", "0.048 %", "0.7 分钟"), ("10°", "0.191 %", "2.7 分钟"),
            ("15°", "0.430 %", "6.2 分钟"), ("20°", "0.767 %", "11 分钟"),
            ("30°", "1.741 %", "25.1 分钟")]
    for i, (a, b, c) in enumerate(rows):
        y = 100 + i * 42
        txt(drv, sl, f"a{i}", 80, y, 120, 28, a, size=18, rgb=INK2)
        txt(drv, sl, f"b{i}", 220, y, 200, 28, b, size=18, rgb=INK2)
        txt(drv, sl, f"c{i}", 440, y, 220, 28, c, size=18, rgb=INK2)
    arrow(drv, sl, "a1", 660, 300, 640, 268, rgb=EXP)
    caption(drv, sl, "why", 670, 306, 240, "这一格少了小数位，整列看着像错位", size=12,
            rgb=EXP)
    return sl


def good_table(drv, pres):
    sl = drv.add_slide(pres)
    _frame(drv, sl, "表格：三线表（顶线/表头线/底线），无竖线", "good")
    drv.add_table(sl, [["振幅 θ₀", "周期增量", "每日偏差"],
                       ["5°", "0.048 %", "41 s"],
                       ["30°", "1.741 %", "1504 s"]],
                  60, 110, 760, 150, size=17, cn_font=CN, en_font=EN, rgb=INK2,
                  name="#tbl-good")
    caption(drv, sl, "why", 60, 300, 700,
            "表格靠留白与三条线分区；竖线会把表格切成格子，读起来像 Excel。", size=13,
            rgb=INK2)
    return sl


def bad_table(drv, pres):
    sl = drv.add_slide(pres)
    _frame(drv, sl, "表格：全框线 + 每格填色，信息被线条淹没", "bad")
    from ppt_driver import SaveFormat  # noqa: F401
    t = drv.add_table(sl, [["振幅 θ₀", "周期增量", "每日偏差"],
                           ["5°", "0.048 %", "41 s"],
                           ["30°", "1.741 %", "1504 s"]],
                      60, 110, 760, 150, size=17, cn_font=CN, en_font=EN, rgb=INK2,
                      name="#tbl-bad")
    try:
        for r in range(1, 4):
            for c in range(1, 4):
                cell = t.Table.Cell(r, c)
                cell.Borders(1).Visible = -1     # 上
                cell.Borders(2).Visible = -1     # 下
                cell.Borders(3).Visible = -1     # 左
                cell.Borders(4).Visible = -1     # 右
                if r % 2 == 0:
                    cell.Shape.Fill.ForeColor.RGB = 0xEEEEEE
                    cell.Shape.Fill.Visible = -1
    except Exception:                        # noqa: BLE001
        pass
    caption(drv, sl, "why", 60, 300, 700,
            "全框线 + 隔行底纹：读者的眼睛先看格子再看数字，表格反而更难读。", size=13,
            rgb=EXP)
    return sl


def good_alignment(drv, pres):
    sl = drv.add_slide(pres)
    _frame(drv, sl, "对齐：三条内容共用一条左基线", "good")
    for i, line in enumerate(["预压决定是否脱开", "轮速决定窗口宽窄",
                              "判据决定能不能验收"]):
        txt(drv, sl, f"l{i}", 80, 110 + i * 56, 600, 40, line, size=20, rgb=INK2)
    arrow(drv, sl, "base", 80, 300, 80, 96, rgb=ACCENT, head=False, weight=2.0)
    caption(drv, sl, "why", 100, 286, 600, "三条左边缘完全对齐", size=13, rgb=MUTED)
    return sl


def bad_alignment(drv, pres):
    sl = drv.add_slide(pres)
    _frame(drv, sl, "对齐：每条左边缘差 6~14pt，看着像手抖", "bad")
    for i, (line, dx) in enumerate([("预压决定是否脱开", 0),
                                    ("轮速决定窗口宽窄", 9),
                                    ("判据决定能不能验收", 15)]):
        txt(drv, sl, f"l{i}", 80 + dx, 110 + i * 56, 600, 40, line, size=20,
            rgb=INK2)
    arrow(drv, sl, "base", 80, 300, 80, 96, rgb=EXP, head=False, weight=2.0)
    caption(drv, sl, "why", 100, 286, 620, "三条左边缘分别偏 0 / 9 / 15pt", size=13,
            rgb=EXP)
    return sl


def good_text_volume(drv, pres):
    sl = drv.add_slide(pres)
    _frame(drv, sl, "文字量：一页三句，剩下交给讲", "good")
    txt(drv, sl, "t", 80, 100, 700, 44, "三档轮速，三种失稳", size=30, bold=True,
        rgb=INK2)
    for i, line in enumerate(["极低速：轮组停转", "次低速：周期性跳动",
                              "较高：打滑、转速掉"]):
        txt(drv, sl, f"l{i}", 80, 180 + i * 54, 700, 40, line, size=18, rgb=INK2)
    caption(drv, sl, "why", 80, 360, 700, "全页约 60 字", size=13, rgb=MUTED)
    return sl


def bad_text_volume(drv, pres):
    sl = drv.add_slide(pres)
    _frame(drv, sl, "文字量：整段贴上去（>200 字），观众会先读完再听", "bad")
    txt(drv, sl, "t", 80, 92, 760, 36, "三档轮速与失稳形态", size=26, bold=True,
        rgb=INK2)
    para = ("极低速时驱动轮与盘缘之间的摩擦不足以克服静摩擦，轮组停转，"
            "盘被托住不动，此时预压过小是主因；次低速时接触点周期性脱开，"
            "盘被弹起后重新落回，形成可观测的跳动，幅值随预压增大而减小，"
            "但并非线性下降；较高轮速下接触区温升明显，摩擦系数下降，"
            "出现打滑，转速掉落，需要重新标定预压；以上三档的边界并不固定，"
            "与轮面材质、环境湿度、盘的加工精度都有关，因此必须同批对照。")
    txt(drv, sl, "p", 80, 140, 780, 240, para, size=15, rgb=INK2)
    caption(drv, sl, "why", 80, 396, 760,
            "整页约 190 字且是一段话：观众会在你开口前读完，然后等你讲完。",
            size=12, rgb=EXP)
    return sl


EXAMPLES = [
    ("good-type-scale.png", good_type_scale),
    ("bad-type-scale.png", bad_type_scale),
    ("good-math.png", good_math),
    ("bad-math.png", bad_math),
    ("good-density.png", good_density),
    ("bad-density.png", bad_density),
    ("bad-small-grey.png", bad_small_grey),
    ("bad-double-number.png", bad_double_number),
    ("good-chart-build.png", good_chart_build),
    ("good-numbers.png", good_numbers),
    ("bad-numbers.png", bad_numbers),
    ("good-table.png", good_table),
    ("bad-table.png", bad_table),
    ("good-alignment.png", good_alignment),
    ("bad-alignment.png", bad_alignment),
    ("good-text-volume.png", good_text_volume),
    ("bad-text-volume.png", bad_text_volume),
]

LATEX = {
    "good-math.png": r"T = 4\sqrt{\frac{L}{g}}\,K\!\left(\sin\frac{\theta_0}{2}\right)",
}


def build(out: Path) -> list[Path]:
    from ppt_driver import PowerPointDriver, SaveFormat

    out.mkdir(parents=True, exist_ok=True)
    tmpdir = Path(tempfile.mkdtemp(prefix="review_"))
    deck = tmpdir / "examples.pptx"

    with PowerPointDriver() as drv:
        pres = drv.new_presentation(13.333, 7.5)
        for _name, fn in EXAMPLES:
            fn(drv, pres)
        drv.save(pres, str(deck), SaveFormat.PPTX)
        pngdir = tmpdir / "png"
        pngdir.mkdir()
        pres.Export(str(pngdir), "PNG", 1600, 900)
        drv.close(pres)

    # inject the real equation, then re-render just that page
    idx = [n for n, _ in EXAMPLES].index("good-math.png") + 1
    if "good-math.png" in LATEX:
        injected = tmpdir / "injected.pptx"
        cmd = [sys.executable, str(HERE / "inject_omml.py"), str(deck),
               "-o", str(injected), "--slide", str(idx),
               "--marker", "{{EQ_GOOD}}",
               "--latex", LATEX["good-math.png"]]
        proc = subprocess.run(cmd, capture_output=True)
        if proc.returncode == 0:
            from ppt_driver import PowerPointDriver as PD, SaveFormat as SF
            with PD() as drv:
                pres = drv.open(str(injected))
                try:
                    pres.Slides(idx).Export(
                        str((pngdir / f"幻灯片{idx}.PNG").resolve()), "PNG",
                        1600, 900)
                finally:
                    drv.close(pres)
        else:
            print("WARN: OMML injection failed; good-math.png keeps placeholder text",
                  file=sys.stderr)

    produced: list[Path] = []
    for i, (name, _fn) in enumerate(EXAMPLES, start=1):
        src = next(iter(pngdir.glob(f"*{i}.PNG")), None)
        if src is None:
            print(f"MISSING slide {i} for {name}", file=sys.stderr)
            continue
        dst = out / name
        shutil.copyfile(src, dst)
        produced.append(dst)
        print(f"  {name}  ({dst.stat().st_size / 1024:.0f} KB)")

    shutil.rmtree(tmpdir, ignore_errors=True)
    return produced


def main(argv: list[str] | None = None) -> int:
    for stream in (sys.stdout, sys.stderr):
        enc = (getattr(stream, "encoding", "") or "").lower().replace("-", "")
        if enc != "utf8":
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")  # type: ignore[union-attr]
            except (AttributeError, ValueError):
                pass

    ap = argparse.ArgumentParser(description="Build the review example library.")
    ap.add_argument("--list", action="store_true")
    ap.add_argument("--verify", action="store_true",
                    help="only check the files exist (no PowerPoint)")
    ap.add_argument("--out", default=str(OUT_DIR))
    args = ap.parse_args(argv)

    out = Path(args.out)
    if args.list:
        for name, _fn in EXAMPLES:
            print(out / name)
        return 0
    if args.verify:
        missing = [n for n, _ in EXAMPLES if not (out / n).is_file()]
        small = [n for n, _ in EXAMPLES
                 if (out / n).is_file() and (out / n).stat().st_size < 8000]
        if missing:
            print(f"missing: {', '.join(missing)}", file=sys.stderr)
        if small:
            print(f"suspiciously small: {', '.join(small)}", file=sys.stderr)
        ok = not missing and not small
        print(f"{len(EXAMPLES) - len(missing)}/{len(EXAMPLES)} example(s) present")
        return 0 if ok else 1

    produced = build(out)
    print(f"{len(produced)} example(s) in {out}")
    return 0 if produced else 1


if __name__ == "__main__":
    raise SystemExit(main())
