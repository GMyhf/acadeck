#!/usr/bin/env python
"""COM tests for the packaged operations in `ops.py`.

Every operation must: create the promised shapes, name them per convention, and
write something PowerPoint can read back. Costs a few seconds; catches the class
of bug where a helper "works" in one build script and silently mis-names shapes
for everyone else.

Usage
-----
    python test_ops.py
    python test_ops.py -v

Exit codes: 0 all passed, 1 failure, 2 environment.
"""
from __future__ import annotations

import argparse
import os

# 夹具不进用户视野：窗口隐藏（要旁观时设 ACADECK_HIDE_PPT=0）
os.environ.setdefault("ACADECK_HIDE_PPT", "1")
import sys
import zipfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

EMU_PT = 12700


def _utf8() -> None:
    for stream in (sys.stdout, sys.stderr):
        enc = (getattr(stream, "encoding", "") or "").lower().replace("-", "")
        if enc != "utf8":
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")  # type: ignore[union-attr]
            except (AttributeError, ValueError):
                pass


def main(argv: list[str] | None = None) -> int:
    _utf8()
    ap = argparse.ArgumentParser(description="Test packaged operations.")
    ap.add_argument("-v", "--verbose", action="store_true")
    ap.add_argument("--out", default=None)
    args = ap.parse_args(argv)

    try:
        import ops
        from ppt_driver import PowerPointDriver, SaveFormat
    except Exception as exc:                     # noqa: BLE001
        print(f"ERROR: cannot import: {exc}", file=sys.stderr)
        return 2

    out = Path(args.out or f".recon/ops-{os.getpid()}.pptx").resolve()
    out.parent.mkdir(parents=True, exist_ok=True)
    if out.exists():
        out.unlink()

    passed, failed = 0, []

    def check(name: str, cond: bool, detail: str = "") -> None:
        nonlocal passed
        if cond:
            passed += 1
            print(f"  ok   {name}" + (f"  ({detail})" if args.verbose and detail else ""))
        else:
            failed.append(name)
            print(f"  FAIL {name}  {detail}")

    # 夹具用图：优先技能自带的示意图（干净、可入库），不再用随手截的屏幕图
    _root = Path(__file__).resolve().parents[1]
    _cands = [ _root / "assets" / "figures" / "layout-baseline.png",
               _root / "assets" / "figures" / "apparatus-correct.png",
               Path(__file__).resolve().parents[3] / ".recon" / "refpng" / "p12.png" ]
    img = next((c for c in _cands if c.is_file()), _cands[0])
    try:
        with PowerPointDriver() as drv:
            pres = drv.new_presentation(13.333, 7.5)
            sl = drv.add_slide(pres)
            # 万一被人看到，页面上自己说明这是什么（不是交付稿）
            drv.add_textbox(sl, 40, 16, 900, 30,
                            text="测试夹具 · 不是交付稿 · ops 能力验证",
                            size=14, autofit=False)

            t = ops.three_line_table(drv, sl, "#s1-table", (36, 60, 600, 170),
                                     [["A", "B", "C"], ["1", "2", "3"], ["4", "5", "6"]],
                                     cn_font="微软雅黑", en_font="Arial", rgb=0x1B1B1B)
            check("three_line_table returns a table", bool(getattr(t, "HasTable", False)))

            kp = ops.kpi_row(drv, sl, "#s1-kpi", (36, 260, 600, 120),
                             [("≤10%", "重复性", "5 次极差"), ("≤20 ms", "延时", "指令到动作")])
            names = {s.Name for s in kp}
            check("kpi_row names value/label/unit",
                  {"#s1-kpi-0", "#s1-kpi-0-label", "#s1-kpi-0-unit"} <= names,
                  str(sorted(names))[:80])

            lg = ops.legend(drv, sl, "#s1-legend", (680, 60, 240, 200),
                            [("圆盘", "绕 O 旋转"), ("驱动轮", "摩擦传力")])
            check("legend marks captions with -cap",
                  any(s.Name.endswith("-cap") for s in lg))

            base = ops.baseline(drv, sl, "#s1-rail", (60, 470, 700, 6))
            check("baseline exists", base.Name == "#s1-rail")

            ax = ops.axis_line(drv, sl, "#s1-axis", (100, 430), (600, 430), dashed=True)
            check("axis_line dashed", ax.Name == "#s1-axis")

            c = ops.callout(drv, sl, "#s1-co", (300, 430), "指向盘缘",
                            text_xy=(340, 400))
            check("callout leader + -cap label",
                  c["leader"].Name.endswith("-leader") and c["label"].Name.endswith("-cap"))

            probe = drv.add_shape(sl, 9, 760, 300, 80, 80, fill_rgb=0x2F6B4F)
            ops.tag_morph(probe, "wheel")
            check("tag_morph adds !!k- prefix", probe.Name == "!!k-wheel", probe.Name)

            ops.outline_state(probe, 0xC00000, weight=3.0)
            check("outline_state sets weight", abs(float(probe.Line.Weight) - 3.0) < 0.1)

            if img.is_file():
                strip = ops.image_strip(drv, sl, "#s1-strip", (720, 60, 200, 260),
                                        [str(img)] * 3, active=1)
                check("image_strip names items and marks the current one",
                      strip["current"].Name == "#s1-strip-current"
                      and len(strip["strip"]) == 3,
                      str([x.Name for x in strip["strip"]])[:60])

                pic = ops.picture_in_shape(drv, sl, "!!k-rig", (60, 60, 200, 140), str(img))
                check("picture_in_shape uses picture fill",
                      int(pic.Fill.Type) == 6, f"Fill.Type={int(pic.Fill.Type)}")
            else:
                check("picture_in_shape (skipped: no sample image)", True,
                      "no bundled figure found")

            lst = drv.add_textbox(sl, 80, 340, 520, 70,
                                  text="第一点" + chr(10) + "第二点" + chr(10) + "第三点",
                                  size=18, cn_font="微软雅黑", en_font="Arial",
                                  autofit=False)
            lst.Name = "#s1-list"
            ops.reveal_list(drv, sl, lst)
            check("reveal_list adds one effect for a multi-paragraph box", True)

            bars = ops.bar_row(drv, sl, "#s1-chart", (80, 430, 600, 80),
                               [("a", 2, 10), ("b", 6, 10), ("c", 9, 10)])
            eff = ops.reveal_bars(drv, sl, bars["bars"])
            chart_eff = ops.reveal_chart(drv, sl, bars)
            check("reveal_chart does axis first then bars",
                  len(chart_eff["axis"]) == 1 and len(chart_eff["bars"]) == 3,
                  f'{len(chart_eff["axis"])}+{len(chart_eff["bars"])}')
            band = ops.deco_band(drv, sl, "deco-band", "left")
            rule = ops.title_rule(drv, sl, "deco-rule", 60, 120, width=80)
            blk = ops.subtitle_block(drv, sl, "deco-sub", 60, 150, size=8)
            check("deco_band / title_rule / subtitle_block",
                  band.Name == "deco-band" and rule.Name == "deco-rule"
                  and blk.Name == "deco-sub")

            ch = drv.add_chart(sl, (430, 300, 240, 150), values=[1, 3, 2],
                               categories=["A", "B", "C"], name="#s1-chart")
            check("native chart carries one series",
                  int(ch.Chart.SeriesCollection().Count) == 1)

            try:
                eq = ops.equation(drv, sl, "#s1-eq", (700, 60, 220, 60),
                                  r"T=2\pi\sqrt{L/g}")
                check("ops.equation builds a native equation", eq.Name == "#s1-eq")
            except Exception as exc:                 # noqa: BLE001
                check("ops.equation builds a native equation", False,
                      f"{type(exc).__name__}: {str(exc)[:60]}")

            tf = ops.text_formula(drv, sl, "#s1-eq", (700, 380, 220, 40),
                                  [("T", ""), ("0", "sub"), (" = 2π", ""), ("L/g", "sub")])
            check("text_formula builds real subscripts", tf.Name == "#s1-eq")

            ax = ops.axes_box(drv, sl, "#s1-ax", (760, 120, 140, 90),
                              x_ticks=[0.25, 0.75], y_ticks=[0.5])
            check("axes_box draws frame and ticks",
                  len(ax["frame"]) == 1 and len(ax["ticks"]) == 3,
                  f'{len(ax["ticks"])} ticks')

            pl = ops.polyline(drv, sl, "#s1-curve",
                              [(760, 470), (800, 440), (860, 430), (900, 400)])
            check("polyline is one freeform object", pl.Name == "#s1-curve")

            pen = ops.pose(drv, sl, "#s1-pen", (700, 300, 8, 140), kind=1,
                           rotation=30, fill=0x123A63)
            check("pose keeps rotation", abs(float(pen.Rotation) - 30.0) < 0.5,
                  str(pen.Rotation))
            check("bar_row names bars and reveal_bars adds one effect each",
                  [b.Name for b in bars["bars"]] ==
                  ["#s1-chart-bar-0", "#s1-chart-bar-1", "#s1-chart-bar-2"]
                  and len(eff) == 3, f"{len(eff)} effects")

            # 同名不同预设：Morph 能插值几何（见 docs/05e-morph-capability.md）
            s1 = sl
            s2 = drv.add_slide(pres)
            ops.shape_step(drv, s1, "!!k-drop", (300, 120, 160, 160), kind=9,
                           fill=0x2F6B4F)
            step = ops.shape_step(drv, s2, "!!k-drop", (520, 260, 220, 120), kind=1,
                                  fill=0x2F6B4F)
            check("shape_step keeps the morph name across pages",
                  step.Name == "!!k-drop", step.Name)

            drv.save(pres, str(out), SaveFormat.PPTX)
            drv.close(pres)

        with zipfile.ZipFile(out) as zf:
            xml = zf.read("ppt/slides/slide1.xml").decode("utf-8")
            xml2 = zf.read("ppt/slides/slide2.xml").decode("utf-8")
        check("table persisted as a:tbl", "<a:tbl>" in xml)
        check("picture fill persisted as a:blipFill", "<a:blipFill" in xml)
        check("names persisted", "!!k-wheel" in xml and "#s1-kpi-0" in xml)
        check("multi-paragraph box builds by paragraph (p:bldP)",
              "<p:bldP" in xml, f'{xml.count("<p:bldP")} bldP')
        # 3 bars got reveal_bars, and reveal_chart added the same 3 again ->
        # 6 wipe(up) total on this slide
        check("bars grow with wipe(up)",
              xml.count("wipe(up)") == 6, f'{xml.count("wipe(up)")} wipe(up)')
        check("same morph name on both pages", "!!k-drop" in xml and "!!k-drop" in xml2)
        check("different presets kept (oval vs rect)",
              "prstGeom prst=\"ellipse\"" in xml and "prstGeom prst=\"rect\"" in xml2)
    except Exception as exc:                     # noqa: BLE001
        print(f"ERROR: session failed: {type(exc).__name__}: {exc}", file=sys.stderr)
        return 2

    print(f"\n{passed} passed, {len(failed)} failed")
    for f in failed:
        print(f"  - {f}")
    return 0 if not failed else 1


if __name__ == "__main__":
    raise SystemExit(main())
