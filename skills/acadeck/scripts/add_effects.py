#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""Depth effects -- shadow / glow / soft edge -- through PowerPoint (COM) first.

What this is for
----------------
Flat vector shapes read as "PPT default".  A card "floats" because of one
shadow; a laser "glows" because of one glow ring; a photo is "soft" because its
edge is feathered.  The house parameters (measured against the reference deck,
`reference-deck-analysis.md`):

    outer shadow   blur 6~7 pt, dist 3.5 pt, dir 90°, #333333 @ 62 % transparency
    glow           radius 6 pt, #FF3A3A @ 45 % transparency
    soft edge      radius 4 pt

Normal path: COM (``Shape.Shadow`` / ``Shape.Glow`` / ``Shape.SoftEdge``)
-----------------------------------------------------------------------
Measured 2026-12-06 on this build -- and the ordering matters, every step was
found by inspecting the XML PowerPoint actually wrote:

* ``Shadow`` writes a genuine ``<a:outerShdw>`` (not a preset) **only** if the
  geometry is set while the shadow is *off*::

      sh.Visible = 0; sh.Blur = 6; sh.OffsetX = 0; sh.OffsetY = 3.5
      sh.Visible = -1                    # -> <a:outerShdw blurRad dist dir>
      sh.ForeColor.RGB = bgr("#333333")  # colour ONLY sticks after Visible=-1
      sh.Transparency = 0.62             # alpha sticks only after colour

  Setting ``ForeColor`` before ``Visible = -1`` silently reverts blur/offset to
  the 5 pt/45° default; setting ``Type`` writes a ``<a:prstShdw>`` preset that
  ignores blur/offset/alpha entirely.  Both traps were measured, and this file
  is ordered to avoid them.
* ``Glow.Color`` before ``Radius``, ``Transparency`` **last** -- otherwise the
  alpha is dropped (measured).
* ``SoftEdge.Radius`` works on shapes and pictures; a **group** rejects it with
  "value out of range" (no OOXML soft edge on a group either).

So shadow/glow/soft edge are all reachable without touching the package.
``--offline`` is the exception: it rewrites ``a:effectLst`` in the XML, for the
effects COM cannot express (inner shadow, reflection, several stacked shadows,
blur/fill overlay) or when PowerPoint cannot start.  It is a rescue path, not
the normal one -- say why in the commit message when you use it.

Measurements behind the defaults (this machine)
-----------------------------------------------
* COM ``Shadow`` writes ``<a:outerShdw blurRad="76200" dist="44450"
  dir="5400000">`` for blur 6 pt / dist 3.5 pt / dir 90°, colour ``333333`` with
  ``<a:alpha val="38000"/>`` for 62 % transparency -- exactly the reference
  parameters.  The name survives save + reopen.
* ``ForeColor.RGB`` is **BGR**: ``#FF3A3A`` must be written ``0x3A3AFF``.
* ``Shadow.Transparency`` reads back as ``-2147483648`` (msoUndefined) on a shape
  with no shadow; never compare it to 0.

Usage
-----
    python add_effects.py deck.pptx --prefix "!!k-"                 # COM
    python add_effects.py deck.pptx --names "!!k-laser" --glow-pt 6
    python add_effects.py deck.pptx --prefix "!!k-" --softedge-pt 4
    python add_effects.py deck.pptx --names "!!k-screen" --check
    python add_effects.py deck.pptx --prefix "!!k-" --offline       # XML rescue

Exit codes: 0 ok, 1 nothing matched, 2 bad input / no PowerPoint.
"""
from __future__ import annotations

import argparse
import math
import shutil
import sys
import tempfile
import zipfile
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Sequence, Tuple

P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
A = f"{{{A_NS}}}"
P = f"{{{P_NS}}}"

EMU_PER_PT = 12700

#: spPr child order per ECMA-376: effectLst sits after a:ln
_AFTER = ("effectDag", "scene3d", "sp3d", "extLst")

#: house defaults (see the module docstring for the measurements)
DEFAULTS = dict(blur_pt=6.0, dist_pt=3.5, dir_deg=90.0, transparency=62.0,
                color="333333")
GLOW_DEFAULTS = dict(radius_pt=6.0, transparency=45.0, color="FF3A3A")
SOFTEDGE_DEFAULT = 4.0


def _force_utf8_stdout() -> None:
    for stream in (sys.stdout, sys.stderr):
        enc = (getattr(stream, "encoding", "") or "").lower().replace("-", "")
        if enc != "utf8":
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")  # type: ignore[union-attr]
            except (AttributeError, ValueError):
                pass


def _rgb_to_bgr(color: str) -> int:
    """``"333333"`` -> the BGR integer COM's ``ForeColor.RGB`` expects."""
    value = int(str(color).lstrip("#"), 16)
    r, g, b = (value >> 16) & 0xFF, (value >> 8) & 0xFF, value & 0xFF
    return (b << 16) | (g << 8) | r


def _bgr_to_rgb(value: int) -> str:
    value = int(value) & 0xFFFFFF
    return f"{(value & 0xFF):02X}{((value >> 8) & 0xFF):02X}{((value >> 16) & 0xFF):02X}"


# --------------------------------------------------------------------------- #
# COM engine (normal path)
# --------------------------------------------------------------------------- #
def shadow_shape(shape: Any, *, blur_pt: float = DEFAULTS["blur_pt"],
                 dist_pt: float = DEFAULTS["dist_pt"],
                 dir_deg: float = DEFAULTS["dir_deg"],
                 transparency: float = DEFAULTS["transparency"],
                 color: str = DEFAULTS["color"], verify: bool = True) -> bool:
    """Apply one custom outer shadow.  Returns ``True`` when it was written.

    The write order is the whole trick (see the module docstring): geometry while
    ``Visible = 0``, then ``Visible = -1``, then colour, then transparency.
    Reading ``Transparency`` before the colour write would also reset it.
    """
    sh = shape.Shadow
    # dir is clockwise from +x with y growing downwards (OOXML convention):
    # 90° therefore means "straight down", which is the house shadow.
    dx = float(dist_pt) * math.cos(math.radians(float(dir_deg)))
    dy = float(dist_pt) * math.sin(math.radians(float(dir_deg)))
    sh.Visible = 0
    sh.Blur = float(blur_pt)
    sh.OffsetX = dx
    sh.OffsetY = dy
    sh.Visible = -1
    sh.ForeColor.RGB = _rgb_to_bgr(color)
    sh.Transparency = float(transparency) / 100.0
    if not verify:
        return True
    got = (float(sh.Blur), float(sh.OffsetX), float(sh.OffsetY),
           float(sh.Transparency))
    want = (float(blur_pt), dx, dy, float(transparency) / 100.0)
    bad = [f"{n}: {g:.2f} != {w:.2f}"
           for n, g, w in zip(("blur", "offsetX", "offsetY", "transparency"),
                              got, want)
           if abs(g - w) > 0.6]
    if bad:
        raise RuntimeError("COM shadow read-back disagrees (" + "; ".join(bad)
                           + "); the shape may be too small for this offset")
    return True


def glow_shape(shape: Any, *, radius_pt: float = GLOW_DEFAULTS["radius_pt"],
               transparency: float = GLOW_DEFAULTS["transparency"],
               color: str = GLOW_DEFAULTS["color"], verify: bool = True) -> bool:
    """Apply one glow.  Colour first, radius second, transparency **last**."""
    gl = shape.Glow
    gl.Color.RGB = _rgb_to_bgr(color)
    gl.Radius = float(radius_pt)
    gl.Transparency = float(transparency) / 100.0
    if verify:
        got = (float(gl.Radius), float(gl.Transparency))
        want = (float(radius_pt), float(transparency) / 100.0)
        if abs(got[0] - want[0]) > 0.6 or abs(got[1] - want[1]) > 0.02:
            raise RuntimeError(
                f"COM glow read-back disagrees: radius {got[0]:.2f} != "
                f"{want[0]:.2f} or transparency {got[1]:.2f} != {want[1]:.2f}")
    return True


def softedge_shape(shape: Any, *, radius_pt: float = SOFTEDGE_DEFAULT,
                   verify: bool = True) -> bool:
    """Apply one soft edge.  Groups have no soft edge -- the server refuses."""
    shape.SoftEdge.Radius = float(radius_pt)
    if verify and abs(float(shape.SoftEdge.Radius) - float(radius_pt)) > 0.6:
        raise RuntimeError("COM soft-edge read-back disagrees")
    return True


def _walk_shapes(shapes: Any, out: Optional[List[Any]] = None,
                 depth: int = 0) -> List[Any]:
    """Top-level shapes plus group members (a named member must not be hidden)."""
    out = [] if out is None else out
    try:
        count = int(shapes.Count)
    except Exception:                            # noqa: BLE001
        return out
    for index in range(1, count + 1):
        shape = shapes(index)
        out.append(shape)
        try:
            is_group = int(shape.Type) == 6
        except Exception:                        # noqa: BLE001
            is_group = False
        if is_group and depth < 4:
            try:
                _walk_shapes(shape.GroupItems, out, depth + 1)
            except Exception:                    # noqa: BLE001
                pass
    return out


def _matches(shape: Any, names: Iterable[str], prefix: str) -> bool:
    try:
        name = str(shape.Name)
    except Exception:                            # noqa: BLE001
        return False
    return name in names or (bool(prefix) and name.startswith(prefix))


def describe_effects(shape: Any) -> Dict[str, Any]:
    """What effects a shape currently carries (COM read-back, no writes)."""
    out: Dict[str, Any] = {"name": str(shape.Name), "shadow": False,
                           "glow": 0.0, "softedge": 0.0}
    try:
        out["shadow"] = int(shape.Shadow.Visible) == -1
    except Exception:                            # noqa: BLE001
        pass
    try:
        out["glow"] = float(shape.Glow.Radius)
    except Exception:                            # noqa: BLE001
        pass
    try:
        out["softedge"] = float(shape.SoftEdge.Radius)
    except Exception:                            # noqa: BLE001
        pass
    return out


def apply_effects(pres: Any, *, prefix: str = "!!k-",
                  names: Optional[Iterable[str]] = None,
                  shadow: bool = True, glow: bool = False,
                  softedge: bool = False, check_only: bool = False,
                  shadow_kw: Optional[Dict[str, Any]] = None,
                  glow_kw: Optional[Dict[str, Any]] = None,
                  softedge_kw: Optional[Dict[str, Any]] = None
                  ) -> Tuple[List[str], List[str]]:
    """Apply the selected effects to matching shapes; returns ``(done, problems)``.

    ``done`` holds ``"p<page> <shape>"`` labels; ``problems`` holds
    ``"p<page> <shape>: <why>"`` for shapes the server refused (a group's soft
    edge, a locked picture).  A refusal is reported, never swallowed -- but it
    does not abort the pass, because one odd shape must not leave a deck
    half-effectified.

    Callable with a live presentation (``demo_deck`` uses it before saving), so
    the COM path has one implementation, not two.
    """
    shadow_kw = dict(shadow_kw or {})
    glow_kw = dict(glow_kw or {})
    softedge_kw = dict(softedge_kw or {})
    wanted = set(names or ())
    done: List[str] = []
    problems: List[str] = []
    for page in range(1, int(pres.Slides.Count) + 1):
        slide = pres.Slides(page)
        for shape in _walk_shapes(slide.Shapes):
            try:
                label_name = str(shape.Name)
            except Exception:                    # noqa: BLE001
                continue
            if label_name not in wanted and not (
                    prefix and label_name.startswith(prefix)):
                continue
            label = f"p{page} {label_name}"
            if check_only:
                state = describe_effects(shape)
                if ((shadow and not state["shadow"])
                        or (glow and state["glow"] <= 0)
                        or (softedge and state["softedge"] <= 0)):
                    done.append(label)
                continue
            try:
                if shadow:
                    shadow_shape(shape, **shadow_kw)
                if glow:
                    glow_shape(shape, **glow_kw)
                if softedge:
                    softedge_shape(shape, **softedge_kw)
                done.append(label)
            except Exception as exc:             # noqa: BLE001
                problems.append(f"{label}: {type(exc).__name__}: {exc}")
    return done, problems


def run_com(deck: Path, *, prefix: str, names: Iterable[str], check_only: bool,
            do_shadow: bool, do_glow: bool, do_softedge: bool,
            shadow_kw: Dict[str, Any], glow_kw: Dict[str, Any],
            softedge_kw: Dict[str, Any]) -> Tuple[int, List[str], List[str]]:
    """Open the deck, apply effects, save when something changed."""
    from ppt_driver import PowerPointDriver, SaveFormat

    with PowerPointDriver(lease=not check_only) as drv:
        try:
            open_before = {str(d.get("path", "")).lower()
                           for d in drv.open_decks()}
        except Exception:                        # noqa: BLE001
            open_before = set()
        pres = drv.open(str(deck), read_only=check_only)
        borrowed = str(pres.FullName).lower() in open_before
        try:
            hits, problems = apply_effects(
                pres, prefix=prefix, names=names, shadow=do_shadow,
                glow=do_glow, softedge=do_softedge, check_only=check_only,
                shadow_kw=shadow_kw, glow_kw=glow_kw, softedge_kw=softedge_kw)
            if hits and not check_only:
                drv.save(pres, str(deck), SaveFormat.PPTX)
        finally:
            # Only close a deck this run opened; an already-open one may be the
            # caller's unsaved work.
            if not borrowed:
                PowerPointDriver.close(pres)
    return len(hits), hits, problems


# --------------------------------------------------------------------------- #
# XML engine (offline rescue only)
# --------------------------------------------------------------------------- #
def slide_parts(zf: zipfile.ZipFile) -> List[str]:
    import re
    names = [n for n in zf.namelist()
             if re.fullmatch(r"ppt/slides/slide\d+\.xml", n)]
    return sorted(names, key=lambda n: int(re.search(r"(\d+)", Path(n).stem).group(1)))  # type: ignore[union-attr]


def make_shadow(blur_pt: float, dist_pt: float, dir_deg: float,
                alpha_pct: float, color: str) -> Any:
    """Build the ``<a:effectLst><a:outerShdw>`` fragment (offline path only).

    ``alpha`` is expressed as a positive percentage of *transparency* in the UI,
    but OOXML stores opacity, so it is inverted here: 60% transparency -> 40% alpha.
    """
    from lxml import etree

    eff = etree.Element(f"{A}effectLst", nsmap={"a": A_NS})
    shd = etree.SubElement(eff, f"{A}outerShdw")
    shd.set("blurRad", str(int(blur_pt * EMU_PER_PT)))
    shd.set("dist", str(int(dist_pt * EMU_PER_PT)))
    shd.set("dir", str(int(dir_deg * 60000)))     # 60000 per degree
    shd.set("algn", "ctr")
    shd.set("rotWithShape", "0")
    clr = etree.SubElement(shd, f"{A}srgbClr")
    clr.set("val", color.lstrip("#").upper())
    alpha = etree.SubElement(clr, f"{A}alpha")
    alpha.set("val", str(int((1.0 - alpha_pct / 100.0) * 100000)))
    return eff


def add_to_sp(sp: Any, effect: Any) -> bool:
    """Insert the shadow into a shape's effectLst at the schema-correct position.

    COM already writes ``<a:effectLst>`` for glow effects, so an existing
    container must be *appended to*, not treated as "done". Per ECMA-376 the
    order inside effectLst is: blur, fillOverlay, glow, innerShdw, outerShdw,
    prstShdw, reflection, softEdge.
    """
    from lxml import etree

    sp_pr = sp.find(f"{P}spPr")
    if sp_pr is None:
        return False

    shadow = effect.find(f"{A}outerShdw")
    if shadow is None:
        return False

    holder = sp_pr.find(f"{A}effectLst")
    if holder is None:
        # no effects yet: put a fresh effectLst in after a:ln
        idx = len(sp_pr)
        for i, child in enumerate(sp_pr):
            if etree.QName(child).localname in _AFTER:
                idx = i
                break
        holder = etree.Element(f"{A}effectLst", nsmap={"a": A_NS})
        sp_pr.insert(idx, holder)

    if holder.find(f"{A}outerShdw") is not None:
        return False                       # never stack two shadows

    after = ("prstShdw", "reflection", "softEdge", "scene3d", "sp3d")
    pos = len(holder)
    for i, child in enumerate(holder):
        if etree.QName(child).localname in after:
            pos = i
            break
    holder.insert(pos, etree.fromstring(etree.tostring(shadow)))
    return True


def process(path: Path, prefix: str, names: set, effect: Any,
            check_only: bool) -> Tuple[int, List[str]]:
    """Offline rescue: inject ``outerShdw`` into matching ``p:sp`` shapes."""
    from lxml import etree

    tmp = Path(tempfile.mkdtemp(prefix="effects_")) / path.name
    hits = 0
    touched: List[str] = []

    with zipfile.ZipFile(path) as zin, \
            zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        parts = set(slide_parts(zin))
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename in parts:
                root = etree.fromstring(data)
                changed = False
                for sp in root.iter(f"{P}sp"):
                    c_nv = sp.find(f"{P}nvSpPr/{P}cNvPr")
                    if c_nv is None:
                        continue
                    name = c_nv.get("name", "")
                    if name not in names and not name.startswith(prefix):
                        continue
                    if check_only:
                        hits += 1
                        touched.append(f"{item.filename}:{name}")
                        continue
                    if add_to_sp(sp, effect):
                        hits += 1
                        touched.append(f"{item.filename}:{name}")
                        changed = True
                if changed:
                    data = etree.tostring(root, xml_declaration=True,
                                          encoding="UTF-8", standalone=True)
            zout.writestr(item, data)

    if check_only or hits == 0:
        tmp.unlink(missing_ok=True)
        return hits, touched
    shutil.move(str(tmp), str(path))
    return hits, touched


def run_offline(deck: Path, *, prefix: str, names: Iterable[str], check_only: bool,
                shadow_kw: Dict[str, Any]) -> Tuple[int, List[str]]:
    """XML rescue: only the outer shadow is expressible here (see header)."""
    effect = make_shadow(float(shadow_kw["blur_pt"]), float(shadow_kw["dist_pt"]),
                         float(shadow_kw["dir_deg"]),
                         float(shadow_kw["transparency"]),
                         str(shadow_kw["color"]))
    return process(deck, prefix, set(names), effect, check_only)


# --------------------------------------------------------------------------- #
# CLI
# --------------------------------------------------------------------------- #
def main(argv: Optional[Sequence[str]] = None) -> int:
    _force_utf8_stdout()
    ap = argparse.ArgumentParser(
        description="Add shadow / glow / soft edge (COM first; --offline = XML).")
    ap.add_argument("deck")
    ap.add_argument("--prefix", default="!!k-", help="shape-name prefix to target")
    ap.add_argument("--names", default="", help="explicit comma-separated names")
    ap.add_argument("--shadow", dest="shadow", action="store_true", default=True,
                    help="add the outer shadow (default)")
    ap.add_argument("--no-shadow", dest="shadow", action="store_false",
                    help="skip the shadow (use with --glow-pt / --softedge-pt)")
    ap.add_argument("--blur-pt", type=float, default=DEFAULTS["blur_pt"])
    ap.add_argument("--dist-pt", type=float, default=DEFAULTS["dist_pt"])
    ap.add_argument("--dir-deg", type=float, default=DEFAULTS["dir_deg"])
    ap.add_argument("--transparency", type=float, default=DEFAULTS["transparency"],
                    help="percent, like the PowerPoint UI")
    ap.add_argument("--color", default=DEFAULTS["color"])
    ap.add_argument("--glow-pt", type=float, default=None,
                    help="glow radius in points (omit for no glow)")
    ap.add_argument("--glow-color", default=GLOW_DEFAULTS["color"])
    ap.add_argument("--glow-transparency", type=float,
                    default=GLOW_DEFAULTS["transparency"], help="percent")
    ap.add_argument("--softedge-pt", type=float, default=None,
                    help="soft-edge radius in points (omit for none)")
    ap.add_argument("--check", action="store_true",
                    help="report matching shapes, write nothing")
    ap.add_argument("--offline", action="store_true",
                    help="rescue mode: write a:effectLst XML without PowerPoint "
                         "(outer shadow only)")
    args = ap.parse_args(argv)

    deck = Path(args.deck)
    if not deck.is_file():
        print(f"ERROR: {deck} not found", file=sys.stderr)
        return 2

    names = {n.strip() for n in args.names.split(",") if n.strip()}
    shadow_kw = dict(blur_pt=args.blur_pt, dist_pt=args.dist_pt,
                     dir_deg=args.dir_deg, transparency=args.transparency,
                     color=args.color)
    glow_kw = dict(radius_pt=args.glow_pt or GLOW_DEFAULTS["radius_pt"],
                   transparency=args.glow_transparency, color=args.glow_color)
    softedge_kw = dict(radius_pt=args.softedge_pt or SOFTEDGE_DEFAULT)

    try:
        if args.offline:
            hits, touched = run_offline(deck, prefix=args.prefix, names=names,
                                        check_only=args.check,
                                        shadow_kw=shadow_kw)
            problems: List[str] = []
            for t in touched[:24]:
                print(f"  {t}")
        else:
            hits, touched, problems = run_com(
                deck, prefix=args.prefix, names=names, check_only=args.check,
                do_shadow=args.shadow, do_glow=args.glow_pt is not None,
                do_softedge=args.softedge_pt is not None,
                shadow_kw=shadow_kw, glow_kw=glow_kw, softedge_kw=softedge_kw)
            for t in touched[:24]:
                print(f"  {t}")
            for p in problems[:8]:
                print(f"  ! {p}", file=sys.stderr)
    except Exception as exc:                     # noqa: BLE001
        print(f"ERROR: effect pass failed: {type(exc).__name__}: {exc}",
              file=sys.stderr)
        return 2

    if problems:
        print(f"WARN: {len(problems)} shape(s) refused the effect (see above)",
              file=sys.stderr)
    verb = "would add" if args.check else "added"
    kinds = []
    if args.shadow:
        kinds.append("outerShdw")
    if args.glow_pt is not None:
        kinds.append("glow")
    if args.softedge_pt is not None:
        kinds.append("softEdge")
    label = "+".join(kinds) or "nothing"
    if args.offline:
        label += " (offline XML)"
    print(f"{verb} {label} to {hits} shape(s) in {deck.name}")
    return 0 if hits else 1


if __name__ == "__main__":
    raise SystemExit(main())
