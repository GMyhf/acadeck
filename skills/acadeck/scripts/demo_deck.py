#!/usr/bin/env python
"""End-to-end demo: build a reference-styled mini deck through the native driver.

This is the acceptance artifact for "same visual level as the reference deck".
It reproduces the *mechanism* the forensic report found, not the reference's
content:

* white ground, a **single** accent (``#C00000``), 微软雅黑
* the five hard anchors copied from the reference (title / body column /
  page-number box), in EMU converted to points
* two translucent rounded rectangles on every slide, identical each time; they
  only drift because every slide is a Morph target
* the apparatus figure drawn from **native shapes**, so it stays editable
* one logical page split into two physical slides to demonstrate Morph staging

Two traps this file exists to demonstrate:

1. ``ForeColor.RGB`` is **BGR**. Passing the design hex directly turns red into
   blue; every colour must go through :func:`ole`.
2. LibreOffice-free rendering aside, geometry is in **points** (1 pt = 1/72 in)
   while the reference report is in EMU, hence ``EMU_PER_PT``.

Run it with PowerPoint closed; it starts and quits PowerPoint itself.

Usage
-----
    python demo_deck.py --out ../../output/demo.pptx
    python demo_deck.py --out ... --export-png          # render slides for review
    python demo_deck.py --out ... --verify-only

Exit codes: 0 ok, 1 verification failed, 2 environment problem.
"""
from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

from ppt_driver import (  # noqa: E402
    AnimEffect,
    AnimTrigger,
    MorphOption,
    PowerPointDriver,
    SaveFormat,
    verify_pptx,
)
from compose_page import load_blocks, resolve  # noqa: E402

# --- design tokens, copied from docs/reference-deck-analysis.md ------------
EMU_PER_PT = 12700.0

ACCENT = 0xC00000           # the deck's only accent (design hex, R first)
INK = 0x1B1B1B              # near-black, not pure black
MUTED = 0x5C5C5C
PAPER = 0xFAFAF7
WHITE = 0xFFFFFF
TINT_PLATE = 0xE6E6E6       # apparatus body
TINT_GLASS = 0xDDEEF5       # lens
TINT_MEASURE = 0xF3D9D9     # measurement section
BIG_NUMERAL = 0xE8E8E8      # divider numeral

CN_FONT = "微软雅黑"
EN_FONT = "Arial"

SPECS = Path(__file__).resolve().parent.parent / "assets" / "page-specs"
TOKENS = {
    "colors": {"paper": "#FAFAF7", "ink": "#1B1B1B", "muted": "#5C5C5C",
               "accent": "#C00000", "numeral_tint": "#E8E8E8"},
    "fonts": {"cn": CN_FONT, "en": EN_FONT},
}

TITLE_BOX = (2545656 / EMU_PER_PT, 391493 / EMU_PER_PT,
             6604000 / EMU_PER_PT, 825500 / EMU_PER_PT)   # 200.4, 30.8, 520, 65 pt
BODY_LEFT = 2545656 / EMU_PER_PT                            # 200.4 pt
BODY_RIGHT = 9149656 / EMU_PER_PT                           # 720.4 pt
PAGENUM_BOX = (11176000 / EMU_PER_PT, 381000 / EMU_PER_PT,
               508000 / EMU_PER_PT, 369332 / EMU_PER_PT)
CANVAS_W = 13.333 * 72.0
CANVAS_H = 7.5 * 72.0


def ole(hex_rgb: int) -> int:
    """Convert a design hex (``0xRRGGBB``) to the OLE colour COM expects.

    PowerPoint's ``ForeColor.RGB`` is **BGR**: passing ``0xC00000`` (red) makes
    PowerPoint interpret it as blue. Every colour crossing the COM boundary has
    to go through here -- this is the single most common colour bug in COM
    authored decks.
    """
    r = (hex_rgb >> 16) & 0xFF
    g = (hex_rgb >> 8) & 0xFF
    b = hex_rgb & 0xFF
    return (b << 16) | (g << 8) | r


def decorative(slide, drv: PowerPointDriver) -> None:
    """Two translucent rounded rectangles, identical on every slide.

    This is the reference deck's only cross-slide decoration. Because every
    slide is a Morph target they drift a little and the deck "breathes".
    """
    drv.add_shape(slide, 5, -40, -50, 300, 220,
                  fill_rgb=ole(ACCENT), line_visible=False).Fill.Transparency = 0.92
    drv.add_shape(slide, 5, CANVAS_W - 190, CANVAS_H - 150, 280, 220,
                  fill_rgb=ole(ACCENT), line_visible=False).Fill.Transparency = 0.91


def add_page_number(slide, drv: PowerPointDriver, n: int) -> None:
    """Static number here; a real build should post-process in an ``a:fld`` field.

    ``ppt_driver`` has no field API and writing ``<a:fld type="slidenum">`` is an
    OOXML edit -- see references/07-elements-and-continuity.md §5.2.
    """
    box = drv.add_textbox(slide, *PAGENUM_BOX, text=str(n), size=14,
                          cn_font=CN_FONT, en_font=EN_FONT, rgb=ole(MUTED),
                          autofit=False)
    box.TextFrame.TextRange.ParagraphFormat.Alignment = 3   # right


def add_title(slide, drv: PowerPointDriver, text: str) -> None:
    drv.add_textbox(slide, *TITLE_BOX, text=text, size=32, bold=True,
                    cn_font=CN_FONT, en_font=EN_FONT, rgb=ole(ACCENT),
                    autofit=False)


def soft_shadow(shp, blur: float = 8.0, dx: float = 2.0, dy: float = 3.0,
                transparency: float = 0.62, color: int = 0x000000) -> None:
    """A soft drop shadow -- the cheapest, strongest depth cue there is."""
    try:
        sh = shp.Shadow
        sh.Visible = -1
        sh.Type = 1                 # msoShadow1x (offset)
        sh.Blur = blur
        sh.OffsetX = dx
        sh.OffsetY = dy
        sh.Transparency = transparency
        sh.ForeColor.RGB = ole(color)
    except Exception:               # noqa: BLE001 - cosmetic only
        pass


def glow(shp, radius: float = 8.0, color: int = 0xC00000,
         transparency: float = 0.45) -> None:
    """A halo around a bright object: reads as emitted light."""
    try:
        g = shp.Glow
        g.Radius = radius
        g.Color.RGB = ole(color)
        g.Transparency = transparency
    except Exception:               # noqa: BLE001
        pass


def metal(shp, light: int, dark: int, angle: float = 90.0) -> None:
    """Two-colour gradient that reads as brushed metal / glass."""
    try:
        shp.Fill.Solid()
        shp.Fill.TwoColorGradient(1, 1)     # horizontal style, variant 1
        shp.Fill.ForeColor.RGB = ole(light)
        shp.Fill.BackColor.RGB = ole(dark)
        shp.Fill.GradientAngle = angle
    except Exception:               # noqa: BLE001 - fall back to solid fill
        shp.Fill.Solid()
        shp.Fill.ForeColor.RGB = ole(light)


def specular(drv: PowerPointDriver, slide, x: float, y: float, w: float,
             h: float, name: str, alpha: float = 0.55) -> None:
    """A thin light band on top of a body -- simulates a reflection."""
    hl = drv.add_shape(slide, 1, x, y, max(w, 1), max(h, 1),
                       fill_rgb=ole(0xFFFFFF), line_visible=False)
    hl.Fill.Transparency = 1.0 - alpha
    hl.Name = name


def labeled_shape(slide, drv: PowerPointDriver, shape_type: int,
                   x: float, y: float, w: float, h: float,
                   text: str, fill: int, line: int,
                   size: float = 15.0) -> None:
    """Add an autoshape whose label is actually readable.

    ``Shapes.AddShape`` inherits a theme style whose text is **white**; on a
    light plate that is invisible. Every labelled shape therefore has to set
    its font colour, size and East-Asian face explicitly, and turn word wrap off
    so a short label never breaks inside a small shape.
    """
    shp = drv.add_shape(slide, shape_type, x, y, w, h,
                        fill_rgb=ole(fill), line_rgb=ole(line), text=text)
    tf = shp.TextFrame
    tf.WordWrap = 0                      # msoFalse
    tf.MarginLeft = tf.MarginRight = 0
    tf.MarginTop = tf.MarginBottom = 0
    rng = tf.TextRange
    rng.Font.Size = size
    rng.Font.Bold = 0
    rng.Font.Color.RGB = ole(INK)
    rng.Font.NameFarEast = CN_FONT
    rng.Font.NameAscii = EN_FONT
    rng.ParagraphFormat.Alignment = 2    # centred


def bar(drv: PowerPointDriver, slide, name: str, x: float, y: float,
        w: float, h: float, fill: int, line: int | None = None,
        line_w: float = 1.0) -> None:
    """A rectangle used as a structural element (beam, ruler, leader, fringe)."""
    shp = drv.add_shape(slide, 1, x, y, max(w, 0.8), max(h, 0.8),
                        fill_rgb=ole(fill),
                        line_rgb=ole(line) if line is not None else None,
                        line_visible=line is not None)
    if line is not None:
        shp.Line.Weight = line_w
    shp.Name = name


def ellipse(drv: PowerPointDriver, slide, name: str, x: float, y: float,
            w: float, h: float, fill: int, line: int,
            transparency: float = 0.0) -> None:
    shp = drv.add_shape(slide, 9, x, y, w, h, fill_rgb=ole(fill),
                        line_rgb=ole(line), line_visible=True)
    if transparency:
        shp.Fill.Transparency = transparency
    shp.Name = name


def leader(drv: PowerPointDriver, slide, name: str,
           x1: float, y1: float, x2: float, y2: float, color: int) -> None:
    """A thin leader line plus a dot at the anchored end."""
    length = ((x2 - x1) ** 2 + (y2 - y1) ** 2) ** 0.5
    if length < 1:
        return
    shp = slide.Shapes.AddLine(x1, y1, x2, y2)
    shp.Line.ForeColor.RGB = ole(color)
    shp.Line.Weight = 0.75
    shp.Name = name
    dot = drv.add_shape(slide, 9, x1 - 2, y1 - 2, 4, 4,
                        fill_rgb=ole(color), line_visible=False)
    dot.Name = name + "-dot"


def fringes(drv: PowerPointDriver, slide, x: float, y: float, w: float, h: float,
            count: int = 9) -> None:
    """A fringe pattern made of native hairlines -- no image, still editable."""
    step = w / (count + 1)
    for i in range(count):
        bar(drv, slide, f"#s-fringe{i}", x + step * (i + 1) - 1.2, y, 2.4, h,
            ACCENT if i % 2 == 0 else MUTED)


def hline(drv: PowerPointDriver, slide, name: str, x1: float, y1: float,
          x2: float, y2: float, color: int, weight: float = 1.0,
          dashed: bool = False) -> None:
    shp = slide.Shapes.AddLine(x1, y1, x2, y2)
    shp.Line.ForeColor.RGB = ole(color)
    shp.Line.Weight = weight
    if dashed:
        shp.Line.DashStyle = 4          # msoLineDash
    shp.Name = name


def optics(drv: PowerPointDriver, slide, ox: float, oy: float, k: float,
           stage: int) -> dict:
    """Draw the interferometer as a *system*, not as floating boxes.

    A real optical diagram has a breadboard and an optical axis; without them
    the parts read as scattered rectangles (the classic "AI slide" look).
    ``stage``: 0 = frame + planned axis, 2 = light on, 3 = + fringes.
    """
    def X(v: float) -> float:
        return ox + v * k

    def Y(v: float) -> float:
        return oy + v * k

    axis = 140

    # breadboard rail: gives the parts a common base line
    rail = drv.add_shape(slide, 1, X(-16), Y(axis + 62), 700 * k, 7 * k,
                         fill_rgb=ole(0xEDEDED), line_visible=False)
    rail.Name = "!!k-table"
    metal(rail, 0xF4F4F4, 0xD9D9D9, 90)
    soft_shadow(rail, blur=6, dx=0, dy=2, transparency=0.75)
    # planned optical axis (grey dashed) -> becomes the live beam later
    if stage == 0:
        hline(drv, slide, "!!k-axis", X(118), Y(axis), X(520), Y(axis),
              MUTED, 1.0, dashed=True)

    if stage >= 2:
        # drawn BEFORE the optics so the beam passes behind the lenses
        for i, (bx, bw) in enumerate(((118, 32), (184, 56), (270, 50), (440, 80)), 1):
            halo = drv.add_shape(slide, 1, X(bx), Y(axis - 3.4), bw * k, 6.8 * k,
                                 fill_rgb=ole(ACCENT), line_visible=False)
            halo.Name = f"!!k-beam{i}-halo"
            halo.Fill.Transparency = 0.9
            glow(halo, radius=4, color=ACCENT, transparency=0.55)
            core = drv.add_shape(slide, 1, X(bx), Y(axis - 1.0), bw * k, 2.0 * k,
                                 fill_rgb=ole(0xFF3A3A), line_visible=False)
            core.Name = f"!!k-beam{i}"
            glow(core, radius=2, color=0xFFA0A0, transparency=0.6)

    body = drv.add_shape(slide, 1, X(0), Y(axis - 32), 104 * k, 64 * k,
                         fill_rgb=ole(TINT_PLATE), line_rgb=ole(MUTED))
    body.Name = "!!k-laser"
    metal(body, 0xF2F2F2, 0xC9C9C9, 90)
    soft_shadow(body, blur=10, dx=0, dy=4, transparency=0.55)
    specular(drv, slide, X(3), Y(axis - 27), 96 * k, 5 * k, "deco-spec-laser", alpha=0.5)

    ap = drv.add_shape(slide, 1, X(104), Y(axis - 10), 14 * k, 20 * k,
                       fill_rgb=ole(0x8A8A8A), line_visible=False)
    ap.Name = "!!k-aperture"
    metal(ap, 0xB0B0B0, 0x666666, 0)
    soft_shadow(ap, blur=5, dx=1, dy=2, transparency=0.6)
    for nm, lx, ly, lw, lh in (("!!k-lens1", 150, -36, 34, 72),
                               ("!!k-lens2", 240, -30, 30, 60)):
        lens = drv.add_shape(slide, 9, X(lx), Y(axis + ly), lw * k, lh * k,
                             fill_rgb=ole(TINT_GLASS), line_rgb=ole(0x7FA6B8))
        lens.Name = nm
        lens.Fill.Transparency = 0.35
        soft_shadow(lens, blur=7, dx=2, dy=3, transparency=0.6)
        # specular streak on the glass + a faint rim light
        hl = drv.add_shape(slide, 9, X(lx + lw * 0.18), Y(axis + ly + lh * 0.12),
                           lw * k * 0.22, lh * k * 0.28,
                           fill_rgb=ole(0xFFFFFF), line_visible=False)
        hl.Fill.Transparency = 0.45
        hl.Name = nm + "-hl"
    meas = drv.add_shape(slide, 1, X(320), Y(axis - 16), 120 * k, 32 * k,
                         fill_rgb=ole(TINT_MEASURE), line_rgb=ole(ACCENT))
    meas.Name = "!!k-measure"
    meas.Line.Weight = 1.75
    soft_shadow(meas, blur=7, dx=2, dy=3, transparency=0.6)
    specular(drv, slide, X(322), Y(axis - 13), 116 * k, 4 * k, "deco-spec-meas", alpha=0.4)

    screen = drv.add_shape(slide, 1, X(520), Y(axis - 70), 130 * k, 140 * k,
                           fill_rgb=ole(WHITE), line_rgb=ole(MUTED))
    screen.Name = "!!k-screen"
    soft_shadow(screen, blur=14, dx=3, dy=6, transparency=0.55)

    if stage >= 3:
        fringes(drv, slide, X(520), Y(axis - 70), 130 * k, 140 * k, count=9)

    return {sh.Name: sh for sh in slide.Shapes
            if getattr(sh, "Name", "").startswith(("!!k-", "#s-fringe"))}


def rig_labels(drv: PowerPointDriver, slide, ox: float, oy: float, k: float,
               stage: int) -> None:
    """Three leader labels; the last two show up only once that part exists."""
    def X(v: float) -> float:
        return ox + v * k

    def Y(v: float) -> float:
        return oy + v * k

    axis = 140

    drv.add_textbox(slide, X(-4), Y(axis - 78), 120 * k, 26,
                    text="He-Ne 632.8 nm", size=13,
                    cn_font=CN_FONT, en_font=EN_FONT, rgb=ole(MUTED), autofit=False)
    leader(drv, slide, "deco-lead0", X(52), Y(axis - 34), X(52), Y(axis - 54), MUTED)

    if stage >= 1:
        drv.add_textbox(slide, X(140), Y(axis + 76), 110 * k, 26,
                        text="L1  f=80 mm", size=13,
                        cn_font=CN_FONT, en_font=EN_FONT, rgb=ole(MUTED), autofit=False)
        leader(drv, slide, "deco-lead1", X(167), Y(axis + 70), X(167), Y(axis + 38), MUTED)

    if stage >= 2:
        drv.add_textbox(slide, X(320), Y(axis + 30), 150 * k, 26,
                        text="测量段 L=4 mm", size=13,
                        cn_font=CN_FONT, en_font=EN_FONT, rgb=ole(ACCENT), autofit=False)
        leader(drv, slide, "deco-lead2", X(380), Y(axis + 22), X(380), Y(axis + 14), ACCENT)


def add_block_page(drv: PowerPointDriver, pres, spec_name: str) -> None:
    """Compose a page from the block library, then draw its text primitives.

    Same grid, same palette, same styles as every other page -- only the block
    combination changes. That is what keeps a restrained deck from looking
    monotonous.
    """
    lib = load_blocks()
    spec = json.loads((SPECS / spec_name).read_text(encoding="utf-8"))
    plan = resolve(spec, lib)
    slide = drv.add_slide(pres)
    decorative(slide, drv)

    colors = {k: int(v.lstrip("#"), 16) for k, v in TOKENS["colors"].items()}
    for prim in plan["primitives"]:
        if prim["kind"] == "rule":
            drv.add_shape(slide, 1, prim["x"], prim["y"], max(prim["w"], 1),
                          max(prim["h"], 0.75),
                          fill_rgb=ole(colors.get(prim.get("role_color") or "accent",
                                                 colors["accent"])),
                          line_visible=False).ZOrder(2)
            continue
        if prim["kind"] == "plate":
            shp = drv.add_shape(slide, 5, prim["x"], prim["y"], max(prim["w"], 1),
                               max(prim["h"], 1),
                               fill_rgb=ole(colors.get(prim.get("role_color") or "accent",
                                                       colors["accent"])),
                               line_visible=False)
            shp.Fill.Transparency = 0.93
            shp.ZOrder(1)
            continue
        if prim["kind"] == "pending" or not prim.get("text"):
            continue
        role_color = colors.get(prim.get("role_color") or "ink", colors["ink"])
        drv.add_textbox(slide, prim["x"], prim["y"], prim["w"], prim["h"],
                        text=str(prim["text"]),
                        size=float(prim["size_pt"] or 20),
                        bold=bool(prim.get("bold")),
                        cn_font=CN_FONT, en_font=EN_FONT,
                        rgb=ole(role_color), autofit=False)
    drv.set_morph(slide)


def build(drv: PowerPointDriver, out: Path) -> Path:
    pres = drv.new_presentation(13.333, 7.5)
    try:                      # near-white ground instead of pure #FFFFFF
        pres.SlideMaster.Background.Fill.Solid()
        pres.SlideMaster.Background.Fill.ForeColor.RGB = ole(PAPER)
    except Exception:         # not fatal: keep PowerPoint's default
        pass

    # ---------------- 1. cover (no page number) ----------------
    s = drv.add_slide(pres)
    decorative(s, drv)
    drv.add_textbox(s, BODY_LEFT, 150, 560, 130,
                    text="测量段长度对\n条纹分辨率的影响",
                    size=44, bold=True, cn_font=CN_FONT, en_font=EN_FONT,
                    rgb=ole(INK))
    drv.add_textbox(s, BODY_LEFT, 305, 540, 40,
                    text="Effect of measurement-section length on fringe resolution",
                    size=18, cn_font=CN_FONT, en_font=EN_FONT, rgb=ole(MUTED))
    drv.add_textbox(s, BODY_LEFT, 360, 520, 34,
                    text="物理学院 · 2026 年 11 月", size=16,
                    cn_font=CN_FONT, en_font=EN_FONT, rgb=ole(MUTED))
    drv.set_morph(s)

    # ---------------- 2. table of contents (no page number) ----------------
    s = drv.add_slide(pres)
    decorative(s, drv)
    add_title(s, drv, "目录")
    for i, (num, name) in enumerate([("01", "物理图像"),
                                     ("02", "理论分析"),
                                     ("03", "实验与结论")]):
        y = 160 + i * 74
        drv.add_textbox(s, BODY_LEFT, y, 60, 34, text=num, size=24, bold=True,
                        cn_font=CN_FONT, en_font=EN_FONT, rgb=ole(ACCENT),
                        autofit=False)
        drv.add_textbox(s, BODY_LEFT + 72, y, 380, 34, text=name, size=24,
                        cn_font=CN_FONT, en_font=EN_FONT, rgb=ole(INK),
                        autofit=False)
    drv.set_morph(s)

    # ---------------- 3. divider ----------------
    s = drv.add_slide(pres)
    decorative(s, drv)
    drv.add_textbox(s, BODY_LEFT, 120, 320, 210, text="02", size=180, bold=True,
                    cn_font=CN_FONT, en_font=EN_FONT, rgb=ole(BIG_NUMERAL),
                    autofit=False)
    drv.add_textbox(s, BODY_LEFT + 20, 350, 520, 60, text="理论分析", size=40,
                    bold=True, cn_font=CN_FONT, en_font=EN_FONT, rgb=ole(ACCENT))
    drv.set_morph(s)

    # ---------------- 4. logical page 2 · physical 2.0 : the rig, no light ---
    s = drv.add_slide(pres)
    decorative(s, drv)
    add_title(s, drv, "装置与光路")
    add_page_number(s, drv, 2)
    drv.add_textbox(s, BODY_LEFT, 112, 560, 34,
                    text="一台自建迈克尔逊干涉仪，测量段决定分辨率", size=20,
                    cn_font=CN_FONT, en_font=EN_FONT, rgb=ole(MUTED))
    optics(drv, s, 60, 170, 1.0, stage=0)
    rig_labels(drv, s, 60, 170, 1.0, stage=0)
    drv.add_textbox(s, BODY_LEFT, 470, 560, 40,
                    text="先看骨架：光源 → 两片透镜 → 测量段 → 屏", size=18,
                    cn_font=CN_FONT, en_font=EN_FONT, rgb=ole(INK))
    drv.set_morph(s)

    # ---------------- 5. physical 2.1 : light is laid down leg by leg --------
    s = drv.add_slide(pres)
    decorative(s, drv)
    add_title(s, drv, "光路：逐段接通")
    parts = optics(drv, s, 60, 170, 1.0, stage=2)
    rig_labels(drv, s, 60, 170, 1.0, stage=2)
    # light comes on leg by leg: this is an entrance, not a Morph (light does
    # not "grow" across pages; it appears along the axis in order)
    for i in range(1, 5):
        shp = parts.get(f"!!k-beam{i}")
        if shp is not None:
            drv.add_effect(s, shp, AnimEffect.FADE, AnimTrigger.AFTER_PREVIOUS,
                           duration=0.3)
    drv.add_textbox(s, BODY_LEFT, 470, 560, 40,
                    text="每一段都不是「画」上去的，是和上一页同一个对象长出来的",
                    size=18, cn_font=CN_FONT, en_font=EN_FONT, rgb=ole(INK))
    drv.set_morph(s)

    # ---------------- 6. physical 2.2 : push in on the measurement section ---
    s = drv.add_slide(pres)
    decorative(s, drv)
    add_title(s, drv, "测量段：条纹从这里来")
    optics(drv, s, -392, 26, 1.62, stage=3)
    rig_labels(drv, s, -392, 26, 1.62, stage=3)
    drv.add_textbox(s, BODY_LEFT, 470, 560, 40,
                    text="段长减半 → 条纹数翻倍（下一物理页给数据）", size=18,
                    cn_font=CN_FONT, en_font=EN_FONT, rgb=ole(INK))
    drv.set_morph(s)

    # ---------------- 6. two-column compare (block-composed) ----------------
    add_block_page(drv, pres, "p5-two-col-compare.json")

    # ---------------- 7. KPI row (block-composed) ----------------
    add_block_page(drv, pres, "p6-kpi.json")

    # ---------------- 8. closing ----------------
    s = drv.add_slide(pres)
    decorative(s, drv)
    drv.add_textbox(s, BODY_LEFT, 210, 560, 80, text="谢谢大家", size=60, bold=True,
                    cn_font=CN_FONT, en_font=EN_FONT, rgb=ole(ACCENT))
    drv.add_textbox(s, BODY_LEFT, 300, 560, 34, text="physical.school@example.edu",
                    size=16, cn_font=CN_FONT, en_font=EN_FONT, rgb=ole(MUTED))
    drv.set_morph(s)

    out.parent.mkdir(parents=True, exist_ok=True)
    # 阴影走 COM（Shape.Shadow）：写入顺序见 add_effects.py 文件头；在保存前
    # 应用，包由 PowerPoint 自己写，不做事后改 XML。
    try:
        from add_effects import apply_effects
        hits, problems = apply_effects(pres, prefix="!!k-", shadow=True,
                                       shadow_kw=dict(blur_pt=7.0, dist_pt=3.5,
                                                      dir_deg=90.0,
                                                      transparency=60.0,
                                                      color="000000"))
        print(f"outer shadow added to {len(hits)} shapes")
        for line in problems:
            print(f"WARN: shadow refused on {line}", file=sys.stderr)
    except Exception as exc:            # noqa: BLE001 - cosmetic only
        print(f"WARN: shadow pass skipped: {exc}", file=sys.stderr)
    drv.save(pres, str(out), SaveFormat.PPTX)
    drv.close(pres)
    return out


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description="Build the acadeck demo deck natively.")
    ap.add_argument("--out", default="../../output/demo.pptx")
    ap.add_argument("--export-png", action="store_true")
    ap.add_argument("--verify-only", action="store_true")
    args = ap.parse_args(argv)

    out = Path(args.out).resolve()

    if not args.verify_only:
        try:
            with PowerPointDriver() as drv:
                path = build(drv, out)
        except Exception as exc:  # noqa: BLE001
            print(f"ERROR: native build failed: {exc}", file=sys.stderr)
            return 2
        print(f"built: {path}")

    report = verify_pptx(str(out))
    print(report.summary())

    if args.export_png:
        try:
            with PowerPointDriver() as drv:
                pres = drv.open(str(out))
                png_dir = out.with_suffix("")
                png_dir.mkdir(parents=True, exist_ok=True)
                pres.Export(str(png_dir), "PNG", 1600, 900)
                drv.close(pres)
            print(f"rendered to {png_dir}")
        except Exception as exc:  # noqa: BLE001
            print(f"WARN: PNG export failed: {exc}", file=sys.stderr)

    ok = report.is_16_9 and report.has_morph and report.python_pptx_ok
    if not ok:
        print("VERIFY FAILED: not a valid 16:9 morph deck", file=sys.stderr)
    return 0 if ok else 1


if __name__ == "__main__":
    raise SystemExit(main())
