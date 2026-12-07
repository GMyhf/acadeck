#!/usr/bin/env python
"""Template flow: turn a delivered template into an editable 16:9 blank skeleton.

Why this exists
---------------
``ppt_driver.py`` can *inspect* a template and *add* a slide from a layout, but
it deliberately does not decide policy.  Taking a template into a deck needs
three decisions that are policy, not mechanism, and they live here:

1. **Page size.**  A delivered template is not always 16:9: ``cuhk-psychology``
   is 5.042 x 3.785 in (363 x 272.5 pt).  ``open_skeleton`` rewrites the canvas
   *and* puts every shape on every master and layout back at
   ``original x factor``, so the decoration moves with the layout instead of
   staying in a 5-inch corner of a 13-inch page.
2. **Which layouts are usable.**  A layout name is not a contract: two of the
   delivered templates ship a layout called "Title and Content" that carries
   zero placeholders.  ``list_usable_layouts`` filters on
   ``placeholder_count > 0`` and classifies what each one is good for.
3. **Empty pages only.**  ``add_blank_pages`` creates page shells from a layout.
   It never writes content and never designs a page -- filling is a separate,
   per-page step.

Everything that touches *which pages exist* (clone / move / delete / swap) is
implemented once in :mod:`deck_ops`; this module **imports** those four
operations and adds the verification the raw ops cannot do on their own
(``SlideID`` checks, so a silent no-op cannot pass for success).  It does not
reimplement them.

Usage -- a skeleton in one command
----------------------------------
::

    python template_flow.py skeleton \\
        ../assets/templates/cuhk-psychology-4x3.pptx \\
        --out ../../.recon/templates/e2e/cuhk/cuhk-16x9.pptx
    python template_flow.py layouts ../../.recon/templates/e2e/cuhk/cuhk-16x9.pptx
    python template_flow.py skeleton ... --fit uniform   # no distortion variant

As a library::

    from template_flow import open_skeleton, list_usable_layouts, add_blank_pages

    skel = open_skeleton("assets/templates/cuhk-psychology-4x3.pptx", "out/cuhk-16x9.pptx")
    for row in list_usable_layouts(skel):
        print(row["kind"], row["name"], row["suggested_use"])
    add_blank_pages(skel, "Title and Content", count=3)
    skel.save()

Measured facts this module is built on (PowerPoint COM, this machine)
--------------------------------------------------------------------
* ``Presentation.PageSetup.SlideWidth/SlideHeight`` are in **points**.  Setting
  them does **not** leave shapes alone: PowerPoint silently applies its
  "Maximize" mapping -- every master/layout/slide shape gets ``x * new_w/old_w``
  and ``y * new_h/old_h`` (measured: 363x272.5 -> 960x540 gave exactly
  sx=2.64463 / sy=1.98165 on pictures, freeforms and placeholders alike).
* That mapping is **not usable as-is**: every placeholder in the delivered
  templates has ``TextFrame.AutoSize = 1`` (``ppAutoSizeShapeToFitText``), so the
  automatic resize also collapses each *empty* placeholder's height to one line
  (measured: the body placeholder 140.6 pt -> 21.81 pt).  Therefore the flow
  snapshots every frame **before** the resize and writes the ideal absolute
  frame afterwards.  Writing sticks and survives save + reopen (measured).
* Font sizes are **not** touched by the automatic resize (title 44 pt stayed
  44 pt while the canvas grew 1.98x), so typography has to be rescaled
  explicitly to keep its proportion to the canvas.  Where that write *sticks*
  is narrow: ``TextFrame.TextRange.Font.Size`` on a **layout** shape (including
  an empty placeholder -- it lands in that placeholder's ``a:lstStyle``) and on
  any text run survives a save; writes to ``SlideMaster.TextStyles(2)/(3)``
  (title/body) or to an empty **master** placeholder are accepted, read back
  correctly and then silently dropped at save (measured, twice).  The flow only
  writes what survives.
* A deck with **zero slides** can be created, saved and reopened; masters and
  custom layouts survive (measured: 5 layouts round-trip intact).  Because COM
  read-back can lie about what was persisted, ``open_skeleton`` verifies by
  closing the deck, reopening the saved file and comparing frames/fonts there.
* ``Slides.AddSlide(index, layout)`` works on a zero-slide deck, so the skeleton
  needs no placeholder "page 1".
* ``Slide.Copy()`` + ``Slides.Paste(index)`` copies objects *and* animation;
  ``Slide.MoveTo`` / ``Slide.Delete`` behave as documented; ``Slide.SlideID`` is
  stable across paste/move and is the only reliable proof that an operation
  touched the page it claimed to.
* ``Shape.PlaceholderFormat`` exposes ``.Type`` only -- there is no ``.Idx`` --
  so placeholders are addressed by type + occurrence (same rule as the driver).
* ``CustomLayout`` placeholders happen to carry an explicit ``a:xfrm`` in every
  delivered template, but the snapshot-first rule above makes the flow correct
  even for a layout placeholder whose frame is inherited from the master.

Deliberately NOT done here
--------------------------
* No text is written, no colour is changed, no animation is added.
* No template file is modified: ``open_skeleton`` always writes ``out_path``.
* A template that is already exactly 16:9 is left alone (scale ~= 1): no
  geometry write, no font write.
"""
from __future__ import annotations

import argparse
import atexit
import json
import os
import re
import sys
from dataclasses import dataclass, field
from typing import Any, Dict, Iterable, List, Optional, Sequence, Tuple

_HERE = os.path.dirname(os.path.abspath(__file__))
if _HERE not in sys.path:
    sys.path.insert(0, _HERE)

import deck_ops  # noqa: E402  (page-level ops live there; imported, not copied)
from ppt_driver import (  # noqa: E402
    ComError,
    PowerPointDriver,
    SaveFormat,
    placeholder_type_name,
)

__all__ = [
    "ComError",
    "Skeleton",
    "PageScale",
    "open_skeleton",
    "list_usable_layouts",
    "usable_summary",
    "classify_layout",
    "add_blank_pages",
    "clone_page",
    "move_page",
    "delete_page",
    "swap_pages",
    "close_session",
    "KIND_LABEL",
    "KIND_SUGGESTED_USE",
]

# --------------------------------------------------------------------------- #
# constants
# --------------------------------------------------------------------------- #

PT_PER_INCH: float = 72.0

#: PowerPoint's two stock canvases, in points (the ``PageSetup`` unit).
SIZES_PT: Dict[str, Tuple[float, float]] = {
    "16:9": (960.0, 540.0),      # 13.3333 x 7.5 in
    "4:3": (720.0, 540.0),       # 10 x 7.5 in
}
DEFAULT_SIZE: str = "16:9"

#: ``PpPlaceholderType`` groups used for classification.
CHROME_TYPES = frozenset({13, 14, 15, 16})          # sldNum, hdr, ftr, dt
CONTENT_TYPES = frozenset({2, 4, 7, 8, 9, 10, 11, 12, 17, 18})  # body .. picture
VERTICAL_TYPES = frozenset({5, 6})                 # vertical title / body
TITLE_TYPES = frozenset({1, 3})                    # title / center title

#: Tolerance (pt) when verifying a written frame or font size.
GEOMETRY_TOL_PT: float = 0.75
FONT_TOL_PT: float = 0.75
#: A scale this close to 1 is a no-op: do not touch geometry or typography.
SCALE_EPS: float = 1e-3

#: Sort order and user-facing meaning of each layout kind.
KIND_ORDER: Dict[str, int] = {
    "title": 0, "section": 1, "content": 2, "two_column": 3,
    "multi": 4, "picture": 5, "title_only": 6, "blank": 7, "vertical": 8,
}
KIND_LABEL: Dict[str, str] = {
    "title": "封面（大标题 + 副标题）",
    "section": "章节过渡页",
    "content": "内容页（标题 + 正文）",
    "two_column": "两栏页",
    "multi": "多区域页（3 个以上内容区）",
    "picture": "图文页（图片占位）",
    "title_only": "仅标题页",
    "blank": "空白底页（只有页码/页脚/日期）",
    "vertical": "竖排版式",
}
KIND_SUGGESTED_USE: Dict[str, str] = {
    "title": "汇报首页：主标题 + 副标题（单位、姓名、日期），一个 deck 只用一次",
    "section": "章节过渡：一句话小标题，给长报告切 3-5 个章节",
    "content": "标准正文页：标题 + 一栏要点/段落。最常用，建骨架优先拿它",
    "two_column": "两栏对照：方法 vs 结果、左文右图；也可当“内容 + 图注”",
    "multi": "多区域页：四象限对照/矩阵；占位符多，慎用，容易挤",
    "picture": "图文页：图片占位 + 说明文字，适合装置图、显微照片",
    "title_only": "仅标题页：整页大图、流程图、公式推导的留白页",
    "blank": "空白底页：只有日期/页脚/页码，给手工排版或全幅图片留白",
    "vertical": "竖排版式：中文竖排；横向正文不要用（填字会竖着排）",
}

#: Layout-name hints, checked before the structural classification.
_KIND_IN_TEXT_HINT: Tuple[Tuple[str, str], ...] = (
    ("section", "section"), ("section", "节"), ("section", "过渡"),
    ("section", "divider"), ("section", "chapter"),
)


# --------------------------------------------------------------------------- #
# public data types
# --------------------------------------------------------------------------- #
@dataclass(frozen=True)
class PageScale:
    """The affine map every master / layout shape is put through.

    ``x_new = x_old * sx + ox``, ``y_new = y_old * sy + oy`` (all in points).
    """

    source_pt: Tuple[float, float]
    target_pt: Tuple[float, float]
    sx: float
    sy: float
    ox: float
    oy: float
    fit: str
    #: ``spread`` keeps shapes undistorted while positions are mapped by sx/sy,
    #: so the design's elements fan out to fill the wider canvas instead of
    #: leaving side bands. Sizes use ``size_w``/``size_h``.
    spread: bool = False

    @property
    def is_identity(self) -> bool:
        return (abs(self.sx - 1.0) < SCALE_EPS
                and abs(self.sy - 1.0) < SCALE_EPS
                and abs(self.ox) < SCALE_EPS and abs(self.oy) < SCALE_EPS)

    @property
    def is_uniform(self) -> bool:
        return abs(self.sx - self.sy) < 1e-6

    @property
    def size_w(self) -> float:
        return min(self.sx, self.sy) if self.spread else self.sx

    @property
    def size_h(self) -> float:
        return min(self.sx, self.sy) if self.spread else self.sy

    @property
    def font_scale(self) -> float:
        """Text grows by the *smaller* factor so it can never overflow."""
        return min(self.sx, self.sy)

    def as_dict(self) -> Dict[str, Any]:
        return {
            "source_pt": [round(v, 2) for v in self.source_pt],
            "target_pt": [round(v, 2) for v in self.target_pt],
            "source_in": [round(v / PT_PER_INCH, 4) for v in self.source_pt],
            "target_in": [round(v / PT_PER_INCH, 4) for v in self.target_pt],
            "sx": round(self.sx, 6), "sy": round(self.sy, 6),
            "ox": round(self.ox, 3), "oy": round(self.oy, 3),
            "fit": self.fit, "identity": self.is_identity,
            "uniform": self.is_uniform,
        }


@dataclass
class Skeleton:
    """A live, blank deck plus the measured facts of how it was made.

    ``pres`` is the PowerPoint ``Presentation`` COM object.  Every function in
    this module and in :mod:`deck_ops` accepts this object as the ``deck``
    argument, because it carries ``.pres`` and ``.drv`` itself.
    """

    path: str
    template: str
    pres: Any
    drv: Optional[PowerPointDriver]
    size: str
    scale: PageScale
    deleted_slides: int
    masters: int
    layouts: int
    written_frames: int
    corrected_frames: int
    scaled_style_levels: int
    scaled_runs: int
    font_scale: float
    notes: List[str] = field(default_factory=list)
    warnings: List[str] = field(default_factory=list)

    # -- deck-like surface ------------------------------------------------
    @property
    def page_size_pt(self) -> Tuple[float, float]:
        """``PageSetup`` read back from the live deck, in points."""
        if self.pres is None:
            raise ComError("skeleton is closed", step="Skeleton.page_size_pt")
        try:
            return (float(self.pres.PageSetup.SlideWidth),
                    float(self.pres.PageSetup.SlideHeight))
        except Exception as exc:  # noqa: BLE001
            raise ComError.from_exception(exc, "Skeleton.page_size_pt") from exc

    @property
    def is_16_9(self) -> bool:
        w, h = self.page_size_pt
        return h > 0 and abs(w / h - 16.0 / 9.0) < 0.01

    @property
    def slide_count(self) -> int:
        if self.pres is None:
            raise ComError("skeleton is closed", step="Skeleton.slide_count")
        try:
            return int(self.pres.Slides.Count)
        except Exception as exc:  # noqa: BLE001
            raise ComError.from_exception(exc, "Skeleton.slide_count") from exc

    def save(self, out_path: Optional[str] = None) -> str:
        """Save the live deck to ``out_path`` (default: where it was opened)."""
        if self.pres is None or self.drv is None:
            raise ComError("skeleton is not bound to a live deck/driver",
                           step="Skeleton.save")
        target = os.path.abspath(out_path or self.path)
        try:
            current = os.path.normcase(os.path.abspath(str(self.pres.FullName)))
        except Exception:           # noqa: BLE001
            current = ""
        if os.path.normcase(target) == current:
            # The deck *is* that file; SaveAs() would have to delete an open
            # file (Windows refuses), so save in place.
            try:
                self.pres.Save()
            except Exception as exc:  # noqa: BLE001
                raise ComError.from_exception(exc, f"pres.Save({target})") from exc
            if not os.path.exists(target):
                raise ComError(f"Save reported success but {target} is missing",
                               step="Skeleton.save")
            self.path = target
            return self.path
        self.path = self.drv.save(self.pres, target, SaveFormat.PPTX)
        return self.path

    def close(self) -> None:
        """Close the deck **without** saving (call :meth:`save` first)."""
        if self.pres is not None and self.drv is not None:
            try:
                self.drv.close(self.pres)
            finally:
                self.pres = None

    def describe(self) -> Dict[str, Any]:
        """JSON-safe summary -- what the CLI prints and the report quotes."""
        return {
            "template": self.template,
            "path": self.path,
            "size": self.size,
            "page_pt": [round(v, 2) for v in self.page_size_pt],
            "page_in": [round(v / PT_PER_INCH, 4) for v in self.page_size_pt],
            "is_16_9": self.is_16_9,
            "deleted_slides": self.deleted_slides,
            "slides": self.slide_count,
            "masters": self.masters,
            "layouts": self.layouts,
            "written_frames": self.written_frames,
            "corrected_frames": self.corrected_frames,
            "scaled_style_levels": self.scaled_style_levels,
            "scaled_runs": self.scaled_runs,
            "font_scale": round(self.font_scale, 6),
            "scale": self.scale.as_dict(),
            "notes": list(self.notes),
            "warnings": list(self.warnings),
        }


# --------------------------------------------------------------------------- #
# small helpers
# --------------------------------------------------------------------------- #
def _force_utf8_stdout() -> None:
    for stream in (sys.stdout, sys.stderr):
        enc = (getattr(stream, "encoding", "") or "").lower().replace("-", "")
        if enc != "utf8":
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")  # type: ignore[union-attr]
            except (AttributeError, ValueError):
                pass


def _text(value: Any) -> str:
    if isinstance(value, bytes):
        return value.decode("gbk", "replace")
    return str(value)


def _abspath(path: Any) -> str:
    if path is None or str(path).strip() == "":
        raise ComError("path must not be empty", step="_abspath")
    return os.path.abspath(str(path))


def _pres_of(deck: Any) -> Any:
    """Accept a :class:`Skeleton`, a :class:`deck_ops.DeckSession` or a raw
    ``Presentation`` COM object."""
    pres = getattr(deck, "pres", None)
    return pres if pres is not None else deck


def _drv_of(deck: Any) -> Optional[PowerPointDriver]:
    return getattr(deck, "drv", None)


@dataclass
class _OpsShim:
    """Minimal attribute surface :mod:`deck_ops` needs from a session."""

    pres: Any
    drv: Optional[PowerPointDriver] = None


def _shim(deck: Any, *, need_driver: bool, step: str) -> _OpsShim:
    pres = _pres_of(deck)
    drv = _drv_of(deck)
    if need_driver and drv is None:
        raise ComError(
            f"{step}: the deck is not bound to a PowerPointDriver. Pass the "
            "object returned by open_skeleton() (or deck_ops.open_deck()), "
            "which keeps driver + presentation together.",
            step=step)
    return _OpsShim(pres=pres, drv=drv)


def _run_op(fn: Any, step: str, *args: Any, **kwargs: Any) -> Any:
    """Call a :mod:`deck_ops` function, normalising its errors to ComError."""
    try:
        return fn(*args, **kwargs)
    except ComError:
        raise
    except ValueError as exc:            # deck_ops' argument validation
        raise ComError(f"{step}: {exc}", step=step) from exc
    except Exception as exc:             # noqa: BLE001 - raw COM error
        raise ComError.from_exception(exc, step) from exc


def _slide_ids(pres: Any) -> List[int]:
    try:
        return [int(pres.Slides(i).SlideID)
                for i in range(1, int(pres.Slides.Count) + 1)]
    except Exception as exc:  # noqa: BLE001
        raise ComError.from_exception(exc, "_slide_ids") from exc


def _slides_total(pres: Any) -> int:
    try:
        return int(pres.Slides.Count)
    except Exception as exc:  # noqa: BLE001
        raise ComError.from_exception(exc, "_slides_total") from exc


# --------------------------------------------------------------------------- #
# page size
# --------------------------------------------------------------------------- #
def _parse_size(size: Any) -> Tuple[float, float]:
    """Resolve a size spec to ``(width_pt, height_pt)``.

    Accepts ``"16:9"`` / ``"16x9"`` / ``"4:3"``, a ``"<w>x<h>"`` string, or a
    2-sequence.  Bare numbers are **inches** when both are < 60
    (``13.333x7.5``) and **points** otherwise (``960x540``).
    """
    if isinstance(size, (tuple, list)):
        if len(size) != 2:
            raise ComError(f"size must have two numbers, got {size!r}",
                           step="open_skeleton/size")
        try:
            w, h = float(size[0]), float(size[1])
        except (TypeError, ValueError) as exc:
            raise ComError(f"size is not numeric: {size!r}",
                           step="open_skeleton/size") from exc
        if w <= 0 or h <= 0:
            raise ComError(f"size must be positive, got {size!r}",
                           step="open_skeleton/size")
        return (w * PT_PER_INCH, h * PT_PER_INCH) if max(w, h) < 60 else (w, h)

    spec = _text(size).strip().lower().replace("×", "x")
    spec = spec.replace("：", ":").replace(" ", "")
    if spec in ("16:9", "16x9"):
        return SIZES_PT["16:9"]
    if spec in ("4:3", "4x3"):
        return SIZES_PT["4:3"]
    m = re.fullmatch(r"(\d+(?:\.\d+)?)[:x](\d+(?:\.\d+)?)", spec)
    if m:
        a, b = float(m.group(1)), float(m.group(2))
        if ":" in spec and a > 0 and b > 0:      # aspect ratio, 960 pt wide
            return (960.0, round(960.0 * b / a, 2))
        return _parse_size((a, b))               # "<w>x<h>" dimensions
    raise ComError(
        f"cannot parse size {size!r}; use '16:9', '4:3' or '<w>x<h>' "
        "(inches below 60, points above)", step="open_skeleton/size")


def _read_page_size(pres: Any) -> Tuple[float, float]:
    try:
        return (float(pres.PageSetup.SlideWidth),
                float(pres.PageSetup.SlideHeight))
    except Exception as exc:  # noqa: BLE001
        raise ComError.from_exception(exc, "read page size") from exc


def _design_counts(pres: Any) -> Tuple[int, int]:
    """``(masters, layouts)`` -- the two numbers a skeleton must not lose."""
    try:
        masters = int(pres.Designs.Count)
        layouts = sum(int(pres.Designs(i).SlideMaster.CustomLayouts.Count)
                      for i in range(1, masters + 1))
        return masters, layouts
    except Exception as exc:  # noqa: BLE001
        raise ComError.from_exception(exc, "design counts") from exc


def verify_slide_package(path: str) -> Dict[str, Any]:
    """Check the slide parts of a saved ``.pptx`` are self-consistent (read-only).

    Why a verifier and not trust: the slide-removal step is the one place where
    "it looked fine in PowerPoint" is not evidence.  A stale relationship part or
    a hole in ``slideN.xml`` numbering only shows up when a later tool
    (python-pptx, a template scanner, or PowerPoint's own repair check) walks the
    package.

    Checks
    ------
    * ``ppt/slides/slideN.xml`` is contiguous ``1..N`` (no holes, no strays);
    * every slide part has a ``[Content_Types].xml`` override;
    * ``ppt/_rels/presentation.xml.rels`` has exactly one ``/slide`` relationship
      per part, and every target exists;
    * every ``ppt/slides/_rels/slideN.xml.rels`` belongs to a real slide (no
      orphan relationship parts);
    * ``p:sldIdLst`` has one entry per slide part and each ``r:id`` resolves.

    A zero-slide skeleton passes all of them: no parts, no relationships, and an
    absent or empty ``p:sldIdLst`` both mean "no pages".

    Reading the package is allowed even though writing it is not -- this is a
    verifier, not an editor.
    """
    import zipfile

    from lxml import etree

    P = "http://schemas.openxmlformats.org/presentationml/2006/main"
    R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    problems: List[str] = []
    with zipfile.ZipFile(path) as zf:
        names = set(zf.namelist())
        slide_parts = [n for n in names
                       if re.fullmatch(r"ppt/slides/slide\d+\.xml", n)]
        slide_parts.sort(key=lambda n: int(re.search(r"slide(\d+)", n).group(1)))
        indices = [int(re.search(r"slide(\d+)", n).group(1)) for n in slide_parts]
        if indices != list(range(1, len(indices) + 1)):
            problems.append(f"slide parts are not contiguous from 1: {indices}")

        try:
            ct = etree.fromstring(zf.read("[Content_Types].xml"))
            overrides = {(el.get("PartName") or "").lstrip("/") for el in ct}
        except (KeyError, etree.XMLSyntaxError) as exc:  # noqa: BLE001
            return {"slides": len(slide_parts),
                    "problems": [f"cannot read [Content_Types].xml: {exc}"],
                    "slide_parts": slide_parts}
        for part in slide_parts:
            if part not in overrides:
                problems.append(f"missing content-type override for {part}")

        try:
            rels = etree.fromstring(zf.read("ppt/_rels/presentation.xml.rels"))
        except (KeyError, etree.XMLSyntaxError) as exc:  # noqa: BLE001
            return {"slides": len(slide_parts),
                    "problems": problems + [f"cannot read presentation rels: {exc}"],
                    "slide_parts": slide_parts}
        slide_rels = [(el.get("Id") or "", el.get("Target") or "")
                      for el in rels
                      if (el.get("Type") or "").endswith("/slide")]
        rel_ids = {rid for rid, _t in slide_rels}
        targets = set()
        for rid, target in slide_rels:
            part = (target or "").lstrip("/")
            part = part if part.startswith("ppt/") else "ppt/" + part
            targets.add(part)
            if part not in names:
                problems.append(f"presentation rel {rid} points at missing {part}")
        if len(slide_rels) != len(slide_parts):
            problems.append(f"{len(slide_parts)} slide part(s) but "
                            f"{len(slide_rels)} /slide relationship(s)")
        for part in slide_parts:
            if part not in targets:
                problems.append(f"{part} has no /slide relationship")
        for name in names:
            m = re.fullmatch(r"ppt/slides/_rels/(slide\d+)\.xml\.rels", name)
            if m and f"ppt/slides/{m.group(1)}.xml" not in names:
                problems.append(f"orphan relationship part {name}")

        try:
            pres = etree.fromstring(zf.read("ppt/presentation.xml"))
        except (KeyError, etree.XMLSyntaxError) as exc:  # noqa: BLE001
            return {"slides": len(slide_parts),
                    "problems": problems + [f"cannot read presentation.xml: {exc}"],
                    "slide_parts": slide_parts}
        lst = pres.find(f"{{{P}}}sldIdLst")
        sld_ids = [] if lst is None else list(lst)
        if len(sld_ids) != len(slide_parts):
            problems.append(f"{len(sld_ids)} p:sldId entries but "
                            f"{len(slide_parts)} slide part(s)")
        for sid in sld_ids:
            rid = sid.get(f"{{{R}}}id") or ""
            if rid not in rel_ids:
                problems.append(f"p:sldId references unknown relationship {rid!r}")
    return {"slides": len(slide_parts), "problems": problems,
            "slide_parts": slide_parts}


def _strip_slides_xml(path: str) -> Dict[str, Any]:
    """Offline rescue: delete every slide *part* from the package by rewriting it.

    Kept because of one measured hard limit of the COM route (see
    :func:`_strip_slides_com`): PowerPoint prunes a design that no slide uses the
    moment its last slide is deleted, so a multi-master template cannot be
    emptied through COM without losing layouts.  This function does not touch
    masters or layouts at all.

    Removed: ``ppt/slides/*`` (+ rels), ``ppt/notesSlides/*``,
    ``ppt/comments/*``, their content-type overrides, their presentation
    relationships, the ``p:sldId`` entries (the empty ``p:sldIdLst`` stays --
    PowerPoint and python-pptx both accept it), custom shows and sections (both
    reference slide ids), and ``docProps/app.xml`` counters are zeroed.
    """
    try:
        import zipfile

        from lxml import etree
    except Exception as exc:            # noqa: BLE001
        raise ComError(f"cannot strip slides: {type(exc).__name__}: {exc}",
                       step="open_skeleton/strip") from exc

    tmp = path + ".tmp"
    slides: List[str] = []
    drop: set = set()
    try:
        with zipfile.ZipFile(path) as zin:
            names = zin.namelist()
            slides = [n for n in names
                      if re.fullmatch(r"ppt/slides/slide\d+\.xml", n)]
            if not slides:
                return {"slides_removed": 0, "parts_removed": 0, "method": "xml",
                        "verify": verify_slide_package(path)}
            drop = set(slides)
            drop |= {n for n in names if n.startswith("ppt/slides/_rels/")}
            drop |= {n for n in names if n.startswith("ppt/notesSlides/")}
            drop |= {n for n in names if n.startswith("ppt/comments/")}

            ct = etree.fromstring(zin.read("[Content_Types].xml"))
            for el in list(ct):
                part = el.get("PartName") or ""
                if part.startswith(("/ppt/slides/", "/ppt/notesSlides/",
                                    "/ppt/comments/")):
                    ct.remove(el)

            pres = etree.fromstring(zin.read("ppt/presentation.xml"))
            doomed = []
            for el in pres.iter():
                local = etree.QName(el).localname
                if local == "sldId":                  # keep the empty list
                    doomed.append(el)
                elif local in ("custShowLst", "sectionLst"):
                    parent = el.getparent()
                    if (local == "sectionLst" and parent is not None
                            and etree.QName(parent).localname == "ext"):
                        doomed.append(parent)
                    else:
                        doomed.append(el)
            for el in doomed:
                if el.getparent() is not None:
                    el.getparent().remove(el)

            rels = etree.fromstring(zin.read("ppt/_rels/presentation.xml.rels"))
            for el in list(rels):
                if el.get("Type", "").endswith(("/slide", "/notesSlide",
                                                "/comments")):
                    rels.remove(el)

            app_bytes = None
            if "docProps/app.xml" in names:
                app = etree.fromstring(zin.read("docProps/app.xml"))
                for el in app.iter():
                    local = etree.QName(el).localname
                    if local in ("Slides", "Notes", "HiddenSlides") and el.text:
                        el.text = "0"
                app_bytes = etree.tostring(app, xml_declaration=True,
                                           encoding="UTF-8", standalone=True)

            ct_bytes = etree.tostring(ct, xml_declaration=True,
                                      encoding="UTF-8", standalone=True)
            pres_bytes = etree.tostring(pres, xml_declaration=True,
                                        encoding="UTF-8", standalone=True)
            rels_bytes = etree.tostring(rels, xml_declaration=True,
                                        encoding="UTF-8", standalone=True)

            with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
                for name in names:
                    if name in drop:
                        continue
                    data = zin.read(name)
                    if name == "[Content_Types].xml":
                        data = ct_bytes
                    elif name == "ppt/presentation.xml":
                        data = pres_bytes
                    elif name == "ppt/_rels/presentation.xml.rels":
                        data = rels_bytes
                    elif name == "docProps/app.xml" and app_bytes is not None:
                        data = app_bytes
                    zout.writestr(name, data)
        os.replace(tmp, path)
    except ComError:
        raise
    except Exception as exc:            # noqa: BLE001
        raise ComError(f"cannot strip slide parts from {path}: "
                       f"{type(exc).__name__}: {exc}",
                       step="open_skeleton/strip") from exc
    finally:
        if os.path.exists(tmp):
            try:
                os.remove(tmp)
            except OSError:
                pass
    report = verify_slide_package(path)
    return {"slides_removed": len(slides), "parts_removed": len(drop),
            "method": "xml", "verify": report}


def _strip_slides_com(driver: Any, path: str, *,
                      expect_design: Optional[Tuple[int, int]] = None
                      ) -> Dict[str, Any]:
    """Delete every page through COM (``Slide.Delete``, last page first).

    Runs on a **temporary copy** and only replaces the real file when the design
    survived.  That is not paranoia: measured on the delivered multi-master
    template, deleting the last slide makes PowerPoint prune an unused design
    immediately (``scholar-cn-reference`` went 2 masters / 7 layouts -> 1 / 3),
    which would silently destroy layouts a skeleton exists to keep.  Because the
    work happens on a copy, a refusal leaves the caller an untouched file.

    Raises :class:`ComError` with ``step="strip/design"`` when the design was
    pruned, so the caller can fall back to :func:`_strip_slides_xml` instead of
    guessing.  On success the package is verified with
    :func:`verify_slide_package` before the copy replaces the original.
    """
    import shutil
    import zipfile

    tmp = path + ".com-strip.pptx"
    shutil.copyfile(path, tmp)
    try:
        pres = driver.open(tmp)
        try:
            with zipfile.ZipFile(tmp) as zf:
                before_names = set(zf.namelist())
            total = int(pres.Slides.Count)
            for index in range(total, 0, -1):
                pres.Slides(index).Delete()
                left = int(pres.Slides.Count)
                if left != index - 1:
                    raise ComError(
                        f"Slide.Delete() left {left} page(s) after deleting "
                        f"page {index} (expected {index - 1})", step="strip/delete")
            driver.save(pres, tmp, SaveFormat.PPTX)
            after_design = _design_counts(pres)
        finally:
            PowerPointDriver.close(pres)

        if expect_design is not None and after_design != tuple(expect_design):
            raise ComError(
                f"COM 删页剪掉了未使用的母版：{tuple(expect_design)[0]} 母版 / "
                f"{tuple(expect_design)[1]} 版式 -> {after_design[0]} / "
                f"{after_design[1]}（PowerPoint 在最后一张用到该设计的页被删时"
                f"立即清理）。这个模板要保设计，只能走离线剥离。",
                step="strip/design")

        report = verify_slide_package(tmp)
        if report["problems"]:
            raise ComError(
                "COM 删页后的包不自洽：" + "; ".join(report["problems"][:4]),
                step="strip/verify")
        with zipfile.ZipFile(tmp) as zf:
            after_names = set(zf.namelist())
        os.replace(tmp, path)
        return {"slides_removed": total,
                "parts_removed": len(before_names - after_names),
                "method": "com", "verify": report, "design": after_design}
    finally:
        if os.path.exists(tmp):
            try:
                os.remove(tmp)
            except OSError:
                pass


def _strip_slides_from_package(path: str, *, driver: Any = None,
                               offline: bool = False,
                               expect_design: Optional[Tuple[int, int]] = None
                               ) -> Dict[str, Any]:
    """Empty a saved deck while keeping its masters/layouts (COM first).

    The normal route is ``Slide.Delete()`` from the last page backwards: COM owns
    the package from then on, so no zip rewriting and no relationship bookkeeping
    by hand.  ``offline=True`` skips COM entirely and rewrites the package -- the
    rescue path, and the only route that keeps a *second* design, because
    PowerPoint prunes an unused design as soon as its last page goes (measured).

    Returns ``{"slides_removed", "parts_removed", "method", "verify"[, "fallback"]}``.
    """
    if offline:
        return _strip_slides_xml(path)

    drv = driver
    if drv is None:
        try:
            drv = _ensure_driver()
        except Exception as exc:        # noqa: BLE001
            report = _strip_slides_xml(path)
            report["fallback"] = f"no PowerPoint: {type(exc).__name__}: {exc}"
            return report
    try:
        return _strip_slides_com(drv, path, expect_design=expect_design)
    except Exception as exc:            # noqa: BLE001
        # The temp copy kept `path` intact, so the offline strip is safe here and
        # strictly better than handing back a broken skeleton.  The reason travels
        # with the report so the caller can print it -- no silent downgrade.
        report = _strip_slides_xml(path)
        report["fallback"] = f"{type(exc).__name__}: {exc}"
        return report


def _set_page_size(pres: Any, width_pt: float, height_pt: float) -> None:
    """Set the canvas.

    Measured: this also makes PowerPoint "Maximize"-scale every shape
    (``x * sx``, ``y * sy``) and collapse empty ``spAutoFit`` placeholders to one
    line, which is why :func:`open_skeleton` rewrites every frame afterwards from
    the pre-resize snapshot.
    """
    try:
        pres.PageSetup.SlideWidth = float(width_pt)
        pres.PageSetup.SlideHeight = float(height_pt)
    except Exception as exc:  # noqa: BLE001
        raise ComError.from_exception(exc, "set page size") from exc


def _make_scale(source: Tuple[float, float], target: Tuple[float, float],
                fit: str) -> PageScale:
    src_w, src_h = source
    dst_w, dst_h = target
    if src_w <= 0 or src_h <= 0:
        raise ComError(f"template has a non-positive page size: {source!r}",
                       step="open_skeleton/scale")
    sx = dst_w / src_w
    sy = dst_h / src_h
    ox = oy = 0.0
    mode = (fit or "stretch").strip().lower()
    if mode in ("none", "canvas", "off"):
        sx = sy = 1.0
        mode = "none"
    elif mode in ("uniform", "fit", "contain", "pad"):
        s = min(sx, sy)
        sx = sy = s
        ox = (dst_w - src_w * s) / 2.0
        oy = (dst_h - src_h * s) / 2.0
        mode = "uniform"
    elif mode in ("stretch", "fill", "xy", "maximize"):
        mode = "stretch"
    elif mode in ("spread", "fan"):
        mode = "spread"
    else:
        raise ComError(f"unknown fit {fit!r}; use 'stretch', 'spread', 'uniform' or 'none'",
                       step="open_skeleton/fit")
    return PageScale(source, target, sx, sy, ox, oy, mode, spread=(mode == "spread"))


# --------------------------------------------------------------------------- #
# geometry / typography snapshots (locators, not live COM references)
# --------------------------------------------------------------------------- #
@dataclass(frozen=True)
class _Loc:
    """Where a shape or a font lives, re-resolvable after the page resize."""

    design: int                 # 1-based design/master number
    layout: int                 # 0 = the master itself, else 1-based layout
    shape: int = 0              # 1-based shape number (0 = not a shape)
    run: int = 0                # 1-based run number (0 = style level)
    style: int = 0              # TextStyles style number (0 = not a style)
    level: int = 0              # TextStyles level number

    @property
    def owner(self) -> str:
        base = f"master[{self.design}]" if self.layout == 0 else \
            f"layout[{self.design}.{self.layout}]"
        if self.style:
            return f"{base}.TextStyles({self.style})L{self.level}"
        if self.shape:
            return f"{base}.shape[{self.shape}]"
        return base


@dataclass
class _ShapeBox:
    loc: _Loc
    name: str
    left: float
    top: float
    width: float
    height: float


@dataclass
class _FontTarget:
    loc: _Loc
    owner: str
    size: float


def _shape_name(shape: Any) -> str:
    try:
        return _text(shape.Name)
    except Exception:               # noqa: BLE001
        return "<unnamed>"


def _master_of(pres: Any, design: int) -> Any:
    try:
        return pres.Designs(int(design)).SlideMaster
    except Exception as exc:        # noqa: BLE001
        raise ComError.from_exception(exc, f"master[{design}]") from exc


def _container_of(pres: Any, loc: _Loc) -> Any:
    """``Shapes`` collection that holds ``loc`` (master or layout)."""
    master = _master_of(pres, loc.design)
    if loc.layout == 0:
        return master.Shapes
    try:
        return master.CustomLayouts(int(loc.layout)).Shapes
    except Exception as exc:        # noqa: BLE001
        raise ComError.from_exception(exc, f"layout[{loc.design}.{loc.layout}]") from exc


def _shape_at(pres: Any, loc: _Loc) -> Any:
    try:
        return _container_of(pres, loc)(int(loc.shape))
    except ComError:
        raise
    except Exception as exc:        # noqa: BLE001
        raise ComError.from_exception(exc, f"shape {loc.owner}") from exc


def _font_at(pres: Any, loc: _Loc) -> Any:
    if loc.style:
        try:
            return _master_of(pres, loc.design).TextStyles(int(loc.style)) \
                .Levels(int(loc.level)).Font
        except Exception as exc:    # noqa: BLE001
            raise ComError.from_exception(exc, f"font {loc.owner}") from exc
    shape = _shape_at(pres, loc)
    try:
        if loc.run:
            return shape.TextFrame.TextRange.Runs(int(loc.run)).Font
        return shape.TextFrame.TextRange.Font
    except Exception as exc:        # noqa: BLE001
        raise ComError.from_exception(exc, f"font {loc.owner}") from exc


def _read_font_size(font: Any) -> Optional[float]:
    try:
        value = font.Size
    except Exception:               # noqa: BLE001
        return None
    try:
        size = float(value)
    except (TypeError, ValueError):
        return None
    return size if 0.5 <= size <= 500.0 else None


def _read_frame(shape: Any) -> Tuple[float, float, float, float]:
    try:
        return (float(shape.Left), float(shape.Top),
                float(shape.Width), float(shape.Height))
    except Exception as exc:        # noqa: BLE001
        raise ComError.from_exception(exc, "read shape frame") from exc


def _snapshot_design(pres: Any
                     ) -> Tuple[List[_ShapeBox], List[_FontTarget],
                                List[_FontTarget], int, int]:
    """Read every master/layout frame and font size **before** any write.

    Returns ``(frames, style_fonts, run_fonts, masters, layouts)``.
    """
    frames: List[_ShapeBox] = []
    styles: List[_FontTarget] = []
    runs: List[_FontTarget] = []
    try:
        designs = int(pres.Designs.Count)
    except Exception as exc:        # noqa: BLE001
        raise ComError.from_exception(exc, "enumerate designs") from exc
    layouts_total = 0
    for d in range(1, designs + 1):
        master = _master_of(pres, d)
        try:
            layout_count = int(master.CustomLayouts.Count)
        except Exception as exc:    # noqa: BLE001
            raise ComError.from_exception(exc, f"count layouts of master[{d}]") from exc
        layouts_total += layout_count
        for layout_no in range(0, layout_count + 1):
            loc_base = _Loc(design=d, layout=layout_no)
            shapes = _container_of(pres, loc_base)
            try:
                count = int(shapes.Count)
            except Exception as exc:  # noqa: BLE001
                raise ComError.from_exception(exc, f"count shapes {loc_base.owner}") from exc
            for j in range(1, count + 1):
                loc = _Loc(design=d, layout=layout_no, shape=j)
                shape = _shape_at(pres, loc)
                left, top, width, height = _read_frame(shape)
                frames.append(_ShapeBox(loc=loc, name=_shape_name(shape),
                                        left=left, top=top,
                                        width=width, height=height))
                try:
                    if not bool(shape.HasTextFrame):
                        continue
                    text_frame = shape.TextFrame
                    has_text = bool(text_frame.HasText)
                    # A master placeholder with no text drops the write on save
                    # (measured), so only layouts get their empty placeholders
                    # rescaled -- which is also where AddSlide inherits from.
                    if layout_no == 0 and not has_text:
                        continue
                    range_size = _read_font_size(_font_at(pres, loc))
                    if range_size is not None:
                        runs.append(_FontTarget(loc, loc.owner, range_size))
                        continue
                    if not has_text:
                        continue
                    text_range = text_frame.TextRange
                    for k in range(1, int(text_range.Runs().Count) + 1):
                        run_loc = _Loc(design=d, layout=layout_no, shape=j, run=k)
                        size = _read_font_size(_font_at(pres, run_loc))
                        if size is not None:
                            runs.append(_FontTarget(run_loc, run_loc.owner, size))
                except ComError:
                    raise
                except Exception as exc:  # noqa: BLE001
                    raise ComError.from_exception(
                        exc, f"read text {loc.owner}") from exc
        # Master text styles.  Measured: only TextStyles(1) -- the presentation
        # default text style -- survives SaveAs; writes to TextStyles(2)/(3)
        # (title/body) are accepted, read back correctly, then silently dropped
        # by PowerPoint.  Reading them is still a useful report value.
        for style_no in (1,):
            try:
                levels = int(master.TextStyles(style_no).Levels.Count)
            except Exception:       # noqa: BLE001 - a partial txStyles is legal
                continue
            for level in range(1, min(levels, 5) + 1):
                loc = _Loc(design=d, layout=0, style=style_no, level=level)
                try:
                    font = _font_at(pres, loc)
                except ComError:
                    continue
                size = _read_font_size(font)
                if size is not None:
                    styles.append(_FontTarget(loc, loc.owner, size))
    return frames, styles, runs, designs, layouts_total


def _count_deviations(pres: Any, frames: Sequence[_ShapeBox],
                      scale: PageScale) -> int:
    """How many shapes are *not* already at the ideal frame.

    Read right after the page-size change, this measures what PowerPoint's own
    "Maximize" resize got wrong (its ``spAutoFit`` placeholders collapse).
    """
    deviating = 0
    for box in frames:
        want = _ideal_frame(box, scale)
        current = _read_frame(_shape_at(pres, box.loc))
        if max(abs(c - w) for c, w in zip(current, want)) > GEOMETRY_TOL_PT:
            deviating += 1
    return deviating


def _ideal_frame(box: "_ShapeBox", scale: PageScale) -> Tuple[float, float, float, float]:
    """Where a shape should land after the page resize.

    With ``spread`` the position follows sx/sy (elements fan out) while the size
    follows the smaller factor (nothing is distorted). A full-bleed background
    is the exception: its width is stretched so no side band remains.
    """
    w = box.width * scale.size_w
    h = box.height * scale.size_h
    if scale.spread and box.width >= 0.9 * scale.source_pt[0]:
        w = box.width * scale.sx
    if scale.spread and box.height >= 0.9 * scale.source_pt[1]:
        h = box.height * scale.sy
    return (box.left * scale.sx + scale.ox,
            box.top * scale.sy + scale.oy,
            w, h)


def _apply_frames(pres: Any, frames: Sequence[_ShapeBox],
                  scale: PageScale) -> int:
    """Write the ideal absolute frame of every snapshotted shape.

    Must run **after** :func:`_apply_fonts`: enlarging a run makes PowerPoint
    re-lay-out an ``spAutoFit`` placeholder and rewrite its height, so a frame
    written before the font would be silently undone (measured: the date
    placeholder's 27 pt height became 43.3 pt once its text went 18 -> 35.7 pt).
    """
    written = 0
    for box in frames:
        want = _ideal_frame(box, scale)
        shape = _shape_at(pres, box.loc)
        try:
            shape.Left, shape.Top, shape.Width, shape.Height = want
            written += 1
        except ComError:
            raise
        except Exception as exc:    # noqa: BLE001
            raise ComError(
                f"{box.loc.owner} {box.name!r}: cannot write frame "
                f"({want[0]:.1f},{want[1]:.1f},{want[2]:.1f},{want[3]:.1f}): "
                f"{type(exc).__name__}: {exc}",
                step="open_skeleton/frames") from exc
    return written


def _verify_frames(pres: Any, frames: Sequence[_ShapeBox],
                   scale: PageScale) -> int:
    bad: List[str] = []
    for box in frames:
        want = _ideal_frame(box, scale)
        got = _read_frame(_shape_at(pres, box.loc))
        if max(abs(g - w) for g, w in zip(got, want)) > GEOMETRY_TOL_PT:
            bad.append(f"{box.loc.owner}/{box.name}: want "
                       f"({want[0]:.1f},{want[1]:.1f},{want[2]:.1f},{want[3]:.1f}) "
                       f"got ({got[0]:.1f},{got[1]:.1f},{got[2]:.1f},{got[3]:.1f})")
    if bad:
        detail = "; ".join(bad[:5]) + (f" (+{len(bad) - 5} more)" if len(bad) > 5 else "")
        raise ComError(f"{len(bad)} of {len(frames)} frames are not at the "
                       f"scaled position: {detail}",
                       step="open_skeleton/verify-frames")
    return len(frames)


def _apply_fonts(pres: Any, fonts: Sequence[_FontTarget], factor: float) -> int:
    written = 0
    for target in fonts:
        want = round(target.size * factor, 1)
        try:
            _font_at(pres, target.loc).Size = want
            written += 1
        except ComError:
            raise
        except Exception as exc:    # noqa: BLE001
            raise ComError(
                f"{target.owner}: cannot set font size {target.size:.1f} -> "
                f"{want:.1f}: {type(exc).__name__}: {exc}",
                step="open_skeleton/fonts") from exc
    return written


def _verify_fonts(pres: Any, fonts: Sequence[_FontTarget], factor: float) -> int:
    bad: List[str] = []
    for target in fonts:
        got = _read_font_size(_font_at(pres, target.loc))
        want = round(target.size * factor, 1)
        if got is None or abs(got - want) > FONT_TOL_PT:
            bad.append(f"{target.owner}: want {want:.1f} got {got}")
    if bad:
        detail = "; ".join(bad[:5]) + (f" (+{len(bad) - 5} more)" if len(bad) > 5 else "")
        raise ComError(f"{len(bad)} of {len(fonts)} font sizes did not stick: "
                       f"{detail}", step="open_skeleton/verify-fonts")
    return len(fonts)


def _bbox_notes(frames: Sequence[_ShapeBox], scale: PageScale,
                target: Tuple[float, float], notes: List[str]) -> None:
    """Summarise per-layout decoration extents against the new canvas."""
    per_owner: Dict[str, List[float]] = {}
    for box in frames:
        left = box.left * scale.sx + scale.ox
        top = box.top * scale.sy + scale.oy
        right = left + box.width * scale.sx
        bottom = top + box.height * scale.sy
        key = box.loc.owner.rsplit(".shape", 1)[0]
        acc = per_owner.setdefault(key, [left, top, right, bottom])
        acc[0] = min(acc[0], left)
        acc[1] = min(acc[1], top)
        acc[2] = max(acc[2], right)
        acc[3] = max(acc[3], bottom)
    w, h = target
    outside = [f"{owner} ({l:.0f},{t:.0f})-({r:.0f},{b:.0f})"
               for owner, (l, t, r, b) in sorted(per_owner.items())
               if l < -2.0 or t < -2.0 or r > w + 2.0 or b > h + 2.0]
    if outside:
        notes.append("装饰包围盒超出画布（模板本身如此，多为全出血背景）: "
                     + "; ".join(outside[:5])
                     + (f" (+{len(outside) - 5})" if len(outside) > 5 else ""))
    else:
        notes.append(f"{len(per_owner)} 个母版/版式的装饰包围盒全部落在 "
                     f"{w:.0f}x{h:.0f}pt 画布内（含全出血背景）")


# --------------------------------------------------------------------------- #
# session management
# --------------------------------------------------------------------------- #
_SESSION: Optional[PowerPointDriver] = None


def _ensure_driver(drv: Optional[PowerPointDriver] = None) -> PowerPointDriver:
    """Return *drv*, else the module-owned driver, starting one on demand."""
    if drv is not None:
        return drv
    global _SESSION
    if _SESSION is not None:
        # the module session can outlive its PowerPoint (an earlier operation
        # killed it); a dead session must be replaced, not reused
        try:
            _ = _SESSION.app.Version
        except Exception:                    # noqa: BLE001
            try:
                _SESSION.quit()
            except Exception:                # noqa: BLE001
                pass
            _SESSION = None
    if _SESSION is None:
        watchdog = float(os.environ.get("ACADECK_WATCHDOG_S", "1200"))
        candidate = PowerPointDriver(watchdog_s=watchdog)
        try:
            candidate.start()
        except Exception:
            # never leave a half-started driver behind: a second PowerPoint
            # instance in the same process collides on the per-user singleton
            try:
                candidate.quit()
            except Exception:                # noqa: BLE001
                pass
            raise
        _SESSION = candidate
    return _SESSION


def close_session() -> Dict[str, List[int]]:
    """Quit the module-owned PowerPoint and report orphans.

    Safe to call when no session exists.  A driver the *caller* passed in is
    never touched.
    """
    global _SESSION
    drv, _SESSION = _SESSION, None
    if drv is None:
        return {"preexisting": [], "leaked": [], "remaining": []}
    return drv.quit()


def _atexit_quit() -> None:
    try:
        close_session()
    except Exception:               # noqa: BLE001 - never mask the real error
        pass


atexit.register(_atexit_quit)


# --------------------------------------------------------------------------- #
# layout classification
# --------------------------------------------------------------------------- #
def classify_layout(placeholder_types: Sequence[int],
                    name: str = "") -> Dict[str, Any]:
    """Classify one layout from its placeholder types (pure, no COM).

    ``placeholder_types`` is the list of ``PpPlaceholderType`` integers the
    layout carries; ``name`` is only a tie-break hint (measured: a layout named
    "Title and Content" may carry zero placeholders).

    Returns ``kind`` (a key of :data:`KIND_LABEL`), ``kind_label``,
    ``suggested_use``, ``has_title``, ``has_body``, ``vertical``,
    ``content_placeholders`` (title/body/picture/table/...) and
    ``chrome_placeholders`` (date/footer/slide-number/header only -- a layout
    whose total is all chrome is a blank page with page furniture).
    """
    types = [int(t) for t in placeholder_types]
    tset = set(types)
    # SUBTITLE(4) belongs to a cover, not to the content-area count
    content = [t for t in types if t in CONTENT_TYPES and t != 4]
    chrome = [t for t in types if t in CHROME_TYPES]
    vertical = bool(tset & VERTICAL_TYPES)
    has_title = bool(tset & TITLE_TYPES)
    has_body = bool(tset & (CONTENT_TYPES | VERTICAL_TYPES))
    name = name or ""
    low = name.strip().lower()
    hint = next((kind for kind, needle in _KIND_IN_TEXT_HINT
                 if needle in low or needle in name), "")

    if vertical:
        kind = "vertical"
    elif 3 in tset and 4 in tset:
        kind = "title"
    elif has_title and hint == "section":
        kind = "section"
    elif has_title:
        if 18 in tset:
            kind = "picture"
        elif len(content) >= 3:
            kind = "multi"
        elif len(content) == 2:
            kind = "two_column"
        elif len(content) == 1:
            kind = "content"
        else:
            kind = "title_only"
    else:
        kind = "blank"
    return {
        "kind": kind,
        "kind_label": KIND_LABEL[kind],
        "suggested_use": KIND_SUGGESTED_USE[kind],
        "has_title": has_title,
        "has_body": has_body,
        "vertical": vertical,
        "content_placeholders": len(content),
        "chrome_placeholders": len(chrome),
    }


def _read_layouts(pres: Any) -> List[Dict[str, Any]]:
    """Read every custom layout of every design.

    Same projection as :meth:`PowerPointDriver.list_layouts` (which stays the
    implementation for driver users), but callable on any ``Presentation`` so
    ``list_usable_layouts(deck)`` needs no driver.  ``index`` is the **global**
    1-based layout number accepted by ``Slides.AddSlide`` / :func:`add_blank_pages`.
    """
    rows: List[Dict[str, Any]] = []
    try:
        designs = int(pres.Designs.Count)
    except Exception as exc:        # noqa: BLE001
        raise ComError.from_exception(exc, "enumerate designs") from exc
    for d in range(1, designs + 1):
        master = _master_of(pres, d)
        try:
            layout_count = int(master.CustomLayouts.Count)
            design_name = _text(master.Design.Name)
        except Exception:           # noqa: BLE001 - Design may be unavailable
            design_name = ""
            try:
                layout_count = int(master.CustomLayouts.Count)
            except Exception as exc:  # noqa: BLE001
                raise ComError.from_exception(exc, f"count layouts {d}") from exc
        for i in range(1, layout_count + 1):
            try:
                layout = master.CustomLayouts(i)
                shapes = [layout.Shapes(j)
                          for j in range(1, int(layout.Shapes.Count) + 1)]
            except Exception as exc:  # noqa: BLE001
                raise ComError.from_exception(
                    exc, f"read layout {d}.{i}") from exc
            placeholders: List[Dict[str, Any]] = []
            for shape in shapes:
                try:
                    if int(shape.Type) != 14:        # msoPlaceholder
                        continue
                    ptype = int(shape.PlaceholderFormat.Type)
                except Exception:       # noqa: BLE001
                    continue
                placeholders.append({
                    "ord": len(placeholders),
                    "type": ptype,
                    "type_name": placeholder_type_name(ptype),
                    "name": _shape_name(shape),
                })
            kinds = {p["type"] for p in placeholders}
            rows.append({
                "index": len(rows) + 1,
                "design_index": d,
                "layout_index": i,
                "design_name": design_name,
                "name": _text(layout.Name),
                "placeholder_count": len(placeholders),
                "has_title": bool(kinds & TITLE_TYPES),
                "has_body": bool(kinds & (CONTENT_TYPES | VERTICAL_TYPES)),
                "placeholders": placeholders,
            })
    return rows


def list_usable_layouts(deck: Any, *, include_vertical: bool = True,
                        kinds: Optional[Iterable[str]] = None
                        ) -> List[Dict[str, Any]]:
    """Layouts that actually carry placeholders, grouped by what they are for.

    Parameters
    ----------
    deck:
        The object :func:`open_skeleton` returns (or a
        :class:`deck_ops.DeckSession`, or a raw ``Presentation`` COM object --
        this function only reads).
    include_vertical:
        Keep layouts whose text boxes are vertical (``VERTICAL_TITLE`` /
        ``VERTICAL_BODY``).  Default ``True`` so a report can show them; they
        sort last and carry ``vertical=True``.
    kinds:
        Optional whitelist, e.g. ``["content", "two_column"]``.

    Returns
    -------
    list of dict, sorted by kind: cover -> section -> content -> two-column ->
    multi -> picture -> title-only -> blank -> vertical.  Each row is the
    layout projection plus::

        {"kind": "content", "kind_label": "内容页（标题 + 正文）",
         "suggested_use": "标准正文页：…", "vertical": False,
         "has_title": True, "has_body": True,
         "content_placeholders": 1, "usable": True,
         "summary": "[ 2] 'Title and Content' (5 ph) 内容页（标题 + 正文）"}

    Only layouts with ``placeholder_count > 0`` are returned: a layout with zero
    placeholders produces a completely bare slide, so the caller must never
    trust a layout *name* (measured on the delivered templates).
    """
    pres = _pres_of(deck)
    rows = [row for row in _read_layouts(pres)
            if int(row.get("placeholder_count") or 0) > 0]
    wanted = {str(k).strip().lower() for k in kinds} if kinds else None
    out: List[Dict[str, Any]] = []
    for row in rows:
        info = classify_layout([p["type"] for p in row["placeholders"]],
                               row["name"])
        if info["vertical"] and not include_vertical:
            continue
        if wanted is not None and info["kind"] not in wanted:
            continue
        merged = dict(row)
        merged.update(info)
        merged["usable"] = True
        merged["summary"] = (f"[{row['index']:>2}] {row['name']!r} "
                             f"({row['placeholder_count']} ph) "
                             f"{info['kind_label']}")
        out.append(merged)
    out.sort(key=lambda r: (KIND_ORDER.get(str(r["kind"]), 99),
                            int(r["design_index"]), int(r["layout_index"])))
    return out


def usable_summary(rows: Sequence[Dict[str, Any]]) -> Dict[str, List[str]]:
    """Group :func:`list_usable_layouts` output: ``kind -> [layout name, ...]``."""
    grouped: Dict[str, List[str]] = {}
    for row in rows:
        grouped.setdefault(str(row.get("kind", "?")), []).append(
            str(row.get("name", "?")))
    return grouped


# --------------------------------------------------------------------------- #
# open_skeleton
# --------------------------------------------------------------------------- #
def _restart_driver(driver: Any) -> Any:
    """Quit the current PowerPoint and start a fresh one.

    After ``Close()`` + rewriting the package, the running instance can die on
    the next ``Open()`` (RPC_S_SERVER_UNAVAILABLE). Retrying against a dead
    server is pointless; starting a clean instance is what actually works.
    """
    from ppt_driver import PowerPointDriver

    try:
        driver.quit()
    except Exception:                        # noqa: BLE001
        pass
    fresh = PowerPointDriver()
    fresh.start()
    return fresh


def _reopen_with_retry(driver: Any, path: str, tries: int = 3,
                       delay: float = 1.0) -> Any:
    """Re-open a deck whose bytes changed after it was closed.

    Measured 2026-11-30: ``Close()`` followed immediately by ``Open()`` of the
    same path -- whose contents were rewritten in between -- can crash the
    automation server (``RPC_S_CALL_FAILED``). The package itself is fine (it
    opens in a fresh process), so this is a timing problem: give PowerPoint a
    moment to release the file and retry.
    """
    import time as _time

    last: Optional[Exception] = None
    for attempt in range(1, tries + 1):
        try:
            return driver.open(path)
        except Exception as exc:            # noqa: BLE001
            last = exc
            if attempt < tries:
                _time.sleep(delay * attempt)
    raise ComError(f"cannot reopen {path} after {tries} attempts: {last}",
                   step="open_skeleton/reopen") from last


def open_skeleton(template_path: str, out_path: str, size: str = DEFAULT_SIZE,
                  *, fit: str = "stretch",
                  drv: Optional[PowerPointDriver] = None,
                  font_scale: bool = True, verify: bool = True,
                  offline: bool = False) -> Skeleton:
    """Open a template, make it a blank 16:9 (or *size*) skeleton, save it.

    The operation is: **open -> snapshot -> resize the canvas -> write every
    master/layout frame back at ``original x scale`` -> rescale typography ->
    save as -> delete every example page -> verify**.  The deletion is the last
    step on purpose: PowerPoint prunes an unused design when its last slide goes
    (measured), so the design must be snapshot *and* the deck saved before any
    page is removed.

    Parameters
    ----------
    template_path:
        Delivered ``.pptx`` / ``.potx``.  Only read; never modified.
    out_path:
        Where the skeleton is written (overwritten if it exists).
    size:
        ``"16:9"`` (default, 960 x 540 pt = 13.333 x 7.5 in), ``"4:3"``, or
        ``"<w>x<h>"``.
    fit:
        How a source canvas of a different aspect is mapped:

        * ``"stretch"`` (default) -- independent x/y factors, i.e. PowerPoint's
          own "Maximize".  Relative positions are preserved exactly, so a
          full-bleed band stays full-bleed and a logo flush with the right edge
          stays flush.  The price: a 4:3 -> 16:9 conversion widens pictures by
          33 % (``cuhk-psychology``: 1.332 -> 1.778).
        * ``"uniform"`` -- one factor (the smaller), content centred.  Nothing
          is distorted, but the design no longer fills the canvas: side margins
          appear.  Use it when shapes must keep their aspect (logos, seals).
        * ``"none"`` -- only the canvas changes; shapes keep their point
          coordinates.  Almost never what you want.

    drv:
        Optional :class:`PowerPointDriver` (e.g. one the caller already owns).
        When omitted, a module-owned driver starts on first use and is released
        by :func:`close_session`.
    font_scale:
        Multiply explicit font sizes (master ``txStyles`` + every explicit run
        on masters/layouts) by ``min(sx, sy)`` so typography keeps its
        proportion to the canvas.  Ignored when the canvas does not actually
        change (scale ~= 1), which leaves an already-16:9 template untouched
        apart from the removed example slides.
    verify:
        Re-read every frame and font size and raise :class:`ComError` on a
        mismatch.  This is what proves the layout decoration really moved.
    offline:
        Empty the deck by rewriting the package instead of calling
        ``Slide.Delete()``.  Rescue mode: the COM route is normal, but it cannot
        keep a *second* design alive (PowerPoint prunes an unused design the
        moment its last page is deleted), so a multi-master template also ends up
        here automatically -- with the reason recorded in ``notes``/``warnings``.

    Returns
    -------
    :class:`Skeleton`
        Live deck (``.pres``, zero slides, all original masters/layouts) plus the
        measured facts (``.describe()``).

    Raises
    ------
    ComError
        File missing, PowerPoint rejects the open (corrupt / repair prompt),
        a shape cannot be read or written, the page size does not read back, or
        any verification step disagrees.
    """
    src = _abspath(template_path)
    if not os.path.isfile(src):
        raise ComError(f"template not found: {src}", step="open_skeleton")
    dst = _abspath(out_path)
    if os.path.normcase(src) == os.path.normcase(dst):
        raise ComError("out_path must differ from template_path; the delivered "
                       "template is never modified", step="open_skeleton")
    target = _parse_size(size)
    driver = _ensure_driver(drv)
    notes: List[str] = []
    warnings: List[str] = []

    deck = driver.open(src)
    try:
        try:
            read_only = bool(deck.ReadOnly)
        except Exception:           # noqa: BLE001 - older servers lack it
            read_only = False
        if read_only:
            # PowerPoint opens a file that is already open in the same instance
            # read-only; SaveAs then fails with a bare DISP_E_EXCEPTION. Say so.
            raise ComError(
                f"PowerPoint opened {src} read-only -- it is probably already "
                "open in this PowerPoint instance. Close it first, or pass a "
                "copy of the file.", step="open_skeleton")
        source = _read_page_size(deck)
        notes.append(
            f"模板 {os.path.basename(src)}: 原始画布 "
            f"{source[0] / PT_PER_INCH:.3f}×{source[1] / PT_PER_INCH:.3f} in "
            f"({source[0]:.1f}×{source[1]:.1f} pt, 比例 {source[0] / source[1]:.4f})")

        # 1) snapshot BEFORE the resize: PowerPoint's own resize is lossy
        frames, style_fonts, run_fonts, masters, layouts = _snapshot_design(deck)
        notes.append(f"快照：{masters} 母版 / {layouts} 版式，{len(frames)} 个形状，"
                     f"{len(style_fonts)} 档母版字号 + {len(run_fonts)} 处显式 run 字号")

        # 2) the example slides stay in the deck until after SaveAs. The pages
        #    are deleted afterwards (COM Slide.Delete, last first) because
        #    deleting them here would prune unused masters/layouts immediately
        #    (measured), and the design must survive into the skeleton.
        examples = int(deck.Slides.Count)

        # 3) canvas
        _set_page_size(deck, *target)
        scale = _make_scale(source, target, fit)

        written = corrected = 0
        scaled_styles = scaled_runs = 0
        if scale.is_identity:
            notes.append("画布比例已匹配目标，几何与字号都不动（只剥离示例页）")
        else:
            corrected = _count_deviations(deck, frames, scale)
            notes.append(
                f"画布 {source[0]:.1f}×{source[1]:.1f} → "
                f"{target[0]:.0f}×{target[1]:.0f} pt "
                f"（{target[0] / PT_PER_INCH:.3f}×{target[1] / PT_PER_INCH:.3f} in），"
                f"sx={scale.sx:.4f} sy={scale.sy:.4f}"
                + (f"，居中偏移 ox={scale.ox:.1f}pt oy={scale.oy:.1f}pt"
                   if scale.ox or scale.oy else "")
                + f"（{scale.fit}）")
            if font_scale:
                factor = scale.font_scale
                scaled_styles = _apply_fonts(deck, style_fonts, factor)
                scaled_runs = _apply_fonts(deck, run_fonts, factor)
                notes.append(
                    f"字号 ×{factor:.4f}（min(sx,sy)）：母版默认文本样式 "
                    f"{scaled_styles} 档 + 版式占位符/带字 run {scaled_runs} 处"
                    f"（PowerPoint 改页尺寸时不动字号；实测母版 "
                    f"TextStyles(2/3) 与空母版占位符的写入保存即丢，故只写版式层）")
            else:
                notes.append("font_scale=False：字号保持原磅值")
            written = _apply_frames(deck, frames, scale)
            note = (f"重写 {written} 个母版/版式形状的绝对坐标（σ*原值），"
                    f"在字号之后写")
            if corrected:
                note += (f"；其中 {corrected} 个同时修正了 PowerPoint 自动 "
                         f"Maximize 的偏差（spAutoFit 空占位符被压成一行）")
            notes.append(note)

        # 4) save
        path = driver.save(deck, dst, SaveFormat.PPTX)
        notes.append(f"先带示例页另存 → {path}（{os.path.getsize(path)} 字节）")

        # 5) verify by saving, closing and re-opening: PowerPoint accepts some
        #    writes, reads them back -- and then drops them on save (measured on
        #    SlideMaster.TextStyles), so an in-memory read-back is not evidence.
        PowerPointDriver.close(deck)
        stripped = _strip_slides_from_package(
            path, driver=driver, offline=offline,
            expect_design=(masters, layouts))
        deleted = stripped["slides_removed"]
        how = ("COM Slide.Delete（倒序）" if stripped.get("method") == "com"
               else "离线 XML 剥离")
        if offline and stripped.get("method") != "com":
            how += "（--offline）"
        note = (f"删示例页 {deleted} 张（原 {examples} 张，包内少 "
                f"{stripped['parts_removed']} 个 part）· {how} · "
                f"母版 {masters} / 版式 {layouts} 保住 → "
                f"{os.path.getsize(path)} 字节；再开档复读")
        if stripped.get("fallback"):
            note += f"；COM 未采用：{stripped['fallback']}"
            warnings.append(
                "示例页改用离线 XML 剥离（COM 删页不可用或不保设计）："
                + str(stripped["fallback"])[:300])
        notes.append(note)
        pkg = stripped.get("verify") or {}
        if pkg.get("problems"):
            raise ComError("删页后的包不自洽：" + "; ".join(pkg["problems"][:4]),
                           step="open_skeleton/verify")
        notes.append(
            f"包校验：slide 部件 {pkg.get('slides', deleted)} 个，"
            f"编号连续、_rels 无孤儿、Content-Types 齐全")
        try:
            deck = _reopen_with_retry(driver, path, tries=2, delay=0.8)
        except ComError as exc:
            notes.append(f"同一实例重开失败（{type(exc).__name__}），重启实例再试")
            driver = _restart_driver(driver)
            deck = _reopen_with_retry(driver, path, tries=2, delay=1.0)
        if verify:
            if not scale.is_identity:
                _verify_frames(deck, frames, scale)
                if font_scale:
                    _verify_fonts(deck, style_fonts, scale.font_scale)
                    _verify_fonts(deck, run_fonts, scale.font_scale)
                notes.append("关档重开后复读：所有 frame 与字号都等于 σ*原值")
            got = _read_page_size(deck)
            if (abs(got[0] - target[0]) > GEOMETRY_TOL_PT
                    or abs(got[1] - target[1]) > GEOMETRY_TOL_PT):
                raise ComError(f"page size did not stick: want {target}, got {got}",
                               step="open_skeleton/verify")
            if int(deck.Slides.Count) != 0:
                raise ComError(f"skeleton still has {int(deck.Slides.Count)} slides",
                               step="open_skeleton/verify")
            try:
                got_masters = int(deck.Designs.Count)
                got_layouts = sum(
                    int(deck.Designs(d).SlideMaster.CustomLayouts.Count)
                    for d in range(1, got_masters + 1))
            except Exception as exc:  # noqa: BLE001
                raise ComError.from_exception(exc, "verify masters/layouts") from exc
            if (got_masters, got_layouts) != (masters, layouts):
                raise ComError(
                    f"masters/layouts changed across save: {masters}/{layouts} -> "
                    f"{got_masters}/{got_layouts}", step="open_skeleton/verify")
            notes.append(f"关档重开后复读：PageSetup={got[0]:.1f}×{got[1]:.1f} pt，"
                         f"Slides=0，母版 {got_masters} / 版式 {got_layouts} 未丢")
            if not scale.is_identity:
                _bbox_notes(frames, scale, target, notes)
    except ComError:
        PowerPointDriver.close(deck)
        raise
    except Exception as exc:        # noqa: BLE001
        PowerPointDriver.close(deck)
        raise ComError.from_exception(exc, "open_skeleton") from exc

    return Skeleton(
        path=dst, template=src, pres=deck, drv=driver, size=str(size),
        scale=scale, deleted_slides=deleted, masters=masters, layouts=layouts,
        written_frames=written, corrected_frames=corrected,
        scaled_style_levels=scaled_styles, scaled_runs=scaled_runs,
        font_scale=scale.font_scale, notes=notes, warnings=warnings)


# --------------------------------------------------------------------------- #
# page operations -- delegated to deck_ops, verified here
# --------------------------------------------------------------------------- #
def add_blank_pages(deck: Any, layout_name: Any, count: int = 1,
                    index: Optional[int] = None) -> List[Any]:
    """Create *count* **empty** pages from one layout.

    This is the only place the flow allows a script to create several pages at
    once, and they are page *shells*: the layout's placeholders are instantiated
    (title/body boxes exist, empty), nothing is written into them and no page
    design is generated.  Filling is a separate, per-page step.

    Parameters
    ----------
    deck:
        Object returned by :func:`open_skeleton` (its driver is what resolves
        the layout name through
        :meth:`PowerPointDriver.add_slide_from_layout`).
    layout_name:
        Layout name (exact, then case-insensitive, then unique substring) or a
        global 1-based layout index from :func:`list_usable_layouts`.
    count:
        How many pages (``>= 1``).
    index:
        1-based position of the first new page; ``None`` appends at the end.

    Returns
    -------
    list of PowerPoint ``Slide`` COM objects, in deck order.

    Raises
    ------
    ComError
        Unknown/ambiguous layout, ``count < 1``, bad ``index``, deck not bound to
        a driver, or PowerPoint refusing ``AddSlide``.
    """
    if isinstance(count, bool) or not isinstance(count, int) or count < 1:
        raise ComError(f"count must be an int >= 1, got {count!r}",
                       step="add_blank_pages")
    shim = _shim(deck, need_driver=True, step="add_blank_pages")
    pres = shim.pres
    before_ids = set(_slide_ids(pres))
    before = _slides_total(pres)
    _run_op(deck_ops.add_blank_pages, "add_blank_pages",
            shim, layout_name, count, index)
    after = _slides_total(pres)
    if after != before + count:
        raise ComError(f"AddSlide created {after - before} page(s), expected "
                       f"{count}", step="add_blank_pages")
    created = [pres.Slides(i) for i in range(1, after + 1)
               if int(pres.Slides(i).SlideID) not in before_ids]
    if len(created) != count:
        raise ComError(f"{len(created)} new SlideIDs found, expected {count}",
                       step="add_blank_pages")
    return created


def open_template(template_path: str, out_path: Optional[str] = None, *,
                  drv: Any = None) -> Any:
    """Open a template **as delivered** -- example slides and decoration intact.

    Why this exists: ``open_skeleton`` deletes every example slide and rebuilds
    from blank layouts. That throws away exactly what makes a template useful.
    People open the deck, keep the page that already looks like a cover, and
    replace the words. This is that route's entry point.
    """
    driver = drv or _ensure_driver(None)
    target = template_path
    if out_path:
        import shutil as _sh
        _sh.copyfile(template_path, out_path)
        target = out_path
    try:
        pres = driver.open(target)
    except Exception:                    # noqa: BLE001
        # 会话可能绑到了已断开的 PowerPoint（Presentations 取不到）；重开一次
        try:
            driver.quit()
        except Exception:                # noqa: BLE001
            pass
        driver = _ensure_driver(None)
        pres = driver.open(target)
    driver.activate(pres)
    return pres


def list_example_pages(deck: Any) -> List[Dict[str, Any]]:
    """Describe what each template page *is*, so a build can pick a starting page.

    Returns ``[{index, title, text, shapes, has_table, has_picture}]`` where
    ``text`` is the page's placeholder copy (the scaffolding to be replaced).
    """
    pres = _pres_of(deck)
    out: List[Dict[str, Any]] = []
    for i in range(1, int(pres.Slides.Count) + 1):
        sl = pres.Slides(i)
        texts: List[str] = []
        has_table = has_picture = False
        for sh in sl.Shapes:
            try:
                if sh.HasTable:
                    has_table = True
            except Exception:                # noqa: BLE001
                pass
            try:
                if int(sh.Type) == 13:
                    has_picture = True
            except Exception:                # noqa: BLE001
                pass
            try:
                if sh.HasTextFrame and sh.TextFrame.HasText:
                    t = str(sh.TextFrame.TextRange.Text).strip()
                    if t:
                        texts.append(t)
            except Exception:                # noqa: BLE001
                pass
        title = texts[0] if texts else ""
        out.append({
            "index": i,
            "title": title[:40],
            "text": " | ".join(texts)[:160],
            "shapes": int(sl.Shapes.Count),
            "has_table": has_table,
            "has_picture": has_picture,
        })
    return out


def replace_text(slide: Any, mapping: Dict[str, str]) -> Dict[str, int]:
    """Replace placeholder copy on **one slide**, keeping all formatting.

    Keys may be:
      * ``"ph:title"`` / ``"ph:body"`` / ``"ph:subtitle"`` -- target the first
        placeholder of that type. **This is the normal case**: a template's
        prompt text ("单击此处添加标题") is not stored in ``TextRange.Text``, so
        matching by literal text silently replaces nothing.
      * a shape name;
      * an exact text (works for real text boxes, not for empty placeholders).
    """
    stats: Dict[str, Any] = {"replaced": 0, "missing": 0, "matched": []}
    shapes = slide.Shapes
    for want, new_text in mapping.items():
        hit = False
        for i in range(1, int(shapes.Count) + 1):
            sh = shapes(i)
            name = str(sh.Name)
            ok = False
            if str(want).lower().startswith("ph:"):
                ptype = str(want).split(":", 1)[1].lower()
                try:
                    ph = sh.PlaceholderFormat
                    if ptype in ("title", "ctrtitle") and int(ph.Type) in (1, 13, 3):
                        ok = True
                    elif ptype in ("subtitle",) and int(ph.Type) == 4:
                        ok = True
                    elif ptype in ("body", "content", "obj") and int(ph.Type) in (2, 7):
                        ok = True
                except Exception:            # noqa: BLE001
                    ok = False
            elif name == want:
                ok = True
            else:
                try:
                    if sh.HasTextFrame and sh.TextFrame.HasText and                             str(sh.TextFrame.TextRange.Text).strip() == want:
                        ok = True
                except Exception:            # noqa: BLE001
                    ok = False
            if not ok:
                continue
            try:
                sh.TextFrame.TextRange.Text = new_text
                stats["replaced"] += 1
                stats["matched"].append(name)
                hit = True
                break
            except Exception:                # noqa: BLE001
                continue
        if not hit:
            stats["missing"] += 1
    return stats


def clone_page(deck: Any, src_index: int, count: int = 1,
               after: bool = True) -> List[Any]:
    """Duplicate an existing page ``count`` times (objects + animation come too).

    Delegates to :func:`deck_ops.clone_page`; the new pages are identified by
    ``SlideID`` before/after, so a clipboard no-op cannot pass for success.

    Parameters
    ----------
    src_index:
        1-based page to copy (it is not removed).
    count:
        Number of copies (``>= 1``).
    after:
        Insert copies right after the source (``True``, default) or before it.

    Returns
    -------
    list of the new ``Slide`` COM objects, in deck order.

    Raises
    ------
    ComError
        Index out of range, clipboard/Paste failure, or the page count did not
        grow as expected.
    """
    shim = _shim(deck, need_driver=False, step="clone_page")
    pres = shim.pres
    total = _slides_total(pres)
    if not 1 <= int(src_index) <= total:
        raise ComError(f"index {src_index} out of range 1..{total}",
                       step="clone_page")
    if isinstance(count, bool) or not isinstance(count, int) or count < 1:
        raise ComError(f"count must be an int >= 1, got {count!r}",
                       step="clone_page")
    before_ids = set(_slide_ids(pres))
    _run_op(deck_ops.clone_page, "clone_page", shim, int(src_index), count,
            bool(after))
    after_total = _slides_total(pres)
    if after_total != total + count:
        raise ComError(f"clone produced {after_total - total} page(s), expected "
                       f"{count}", step="clone_page")
    created = [pres.Slides(i) for i in range(1, after_total + 1)
               if int(pres.Slides(i).SlideID) not in before_ids]
    if len(created) != count:
        raise ComError(f"{len(created)} new SlideIDs found, expected {count}",
                       step="clone_page")
    return created


def move_page(deck: Any, from_index: int, to_index: int) -> Any:
    """Move one page to another position (1-based, both directions).

    Returns the moved ``Slide``.  The move is proved by its ``SlideID`` ending up
    at ``to_index``, so a rejected ``MoveTo`` raises instead of silently leaving
    the page where it was.
    """
    shim = _shim(deck, need_driver=False, step="move_page")
    pres = shim.pres
    total = _slides_total(pres)
    for i in (from_index, to_index):
        if not 1 <= int(i) <= total:
            raise ComError(f"index {i} out of range 1..{total}",
                           step="move_page")
    src_id = int(pres.Slides(int(from_index)).SlideID)
    _run_op(deck_ops.move_page, "move_page", shim, int(from_index), int(to_index))
    landed = int(pres.Slides(int(to_index)).SlideID)
    if landed != src_id:
        raise ComError(f"MoveTo({from_index} -> {to_index}) did not happen: "
                       f"SlideID at {to_index} is {landed}, moved page is {src_id}",
                       step="move_page")
    return pres.Slides(int(to_index))


def delete_page(deck: Any, index: int) -> int:
    """Delete one page; returns the ``SlideID`` that disappeared.

    Raises :class:`ComError` on an out-of-range index or if the page count did
    not drop by exactly one.
    """
    shim = _shim(deck, need_driver=False, step="delete_page")
    pres = shim.pres
    total = _slides_total(pres)
    if not 1 <= int(index) <= total:
        raise ComError(f"index {index} out of range 1..{total}",
                       step="delete_page")
    victim = int(pres.Slides(int(index)).SlideID)
    _run_op(deck_ops.delete_page, "delete_page", shim, int(index), 1)
    remaining = _slides_total(pres)
    if remaining != total - 1:
        raise ComError(f"delete changed {total} -> {remaining} pages",
                       step="delete_page")
    if victim in _slide_ids(pres):
        raise ComError(f"page with SlideID {victim} is still present",
                       step="delete_page")
    return victim


def swap_pages(deck: Any, a: int, b: int) -> List[Any]:
    """Exchange the positions of pages ``a`` and ``b`` (nothing else moves).

    Uses :func:`deck_ops.swap_pages` (two ``MoveTo`` calls), then compares the
    whole ``SlideID`` order against the expected permutation so an off-by-one in
    the shift logic cannot pass unnoticed.

    Returns
    -------
    ``[slide_at_a, slide_at_b]`` -- the two exchanged pages.

    Raises
    ------
    ComError
        Out-of-range indices, ``a == b``, or a resulting order that disagrees
        with the expected swap.
    """
    shim = _shim(deck, need_driver=False, step="swap_pages")
    pres = shim.pres
    total = _slides_total(pres)
    for i in (a, b):
        if not 1 <= int(i) <= total:
            raise ComError(f"index {i} out of range 1..{total}",
                           step="swap_pages")
    if int(a) == int(b):
        raise ComError(f"swap_pages(a={a}, b={b}): need two different positions",
                       step="swap_pages")
    before = _slide_ids(pres)
    expected = list(before)
    expected[int(a) - 1], expected[int(b) - 1] = (expected[int(b) - 1],
                                                  expected[int(a) - 1])
    _run_op(deck_ops.swap_pages, "swap_pages", shim, int(a), int(b))
    after = _slide_ids(pres)
    if after != expected:
        raise ComError(f"swap({a},{b}) left the deck as {after}, expected "
                       f"{expected}", step="swap_pages")
    return [pres.Slides(int(a)), pres.Slides(int(b))]


# --------------------------------------------------------------------------- #
# CLI
# --------------------------------------------------------------------------- #
def _print_layouts(rows: Sequence[Dict[str, Any]]) -> None:
    grouped = usable_summary(rows)
    for kind in sorted(grouped, key=lambda k: KIND_ORDER.get(k, 99)):
        print(f"\n[{kind}] {KIND_LABEL.get(kind, kind)} -- "
              f"{KIND_SUGGESTED_USE.get(kind, '')}")
        for row in rows:
            if row["kind"] != kind:
                continue
            print(f"   [{row['index']:>2}] {row['name']!r:<32} "
                  f"ph={row['placeholder_count']}  "
                  f"content={row['content_placeholders']}  "
                  f"design={row['design_index']}")
    print(f"\n{len(rows)} 个可用版式（placeholder_count > 0）")


def main(argv: Optional[Sequence[str]] = None) -> int:
    _force_utf8_stdout()
    parser = argparse.ArgumentParser(
        description="Turn a delivered template into an editable blank skeleton.")
    sub = parser.add_subparsers(dest="cmd", required=True)

    p_open = sub.add_parser("skeleton", help="open template -> blank skeleton")
    p_open.add_argument("template")
    p_open.add_argument("--out", required=True, help="where to write the skeleton")
    p_open.add_argument("--size", default=DEFAULT_SIZE,
                        help="16:9 (default), 4:3 or <w>x<h>")
    p_open.add_argument("--fit", default="stretch",
                        choices=["stretch", "uniform", "none"])
    p_open.add_argument("--no-font-scale", action="store_true")
    p_open.add_argument("--offline", action="store_true",
                        help="rescue: empty the deck by rewriting the package "
                             "instead of Slide.Delete() (needed to keep a second "
                             "design alive)")
    p_open.add_argument("--json", action="store_true")

    p_lay = sub.add_parser("layouts", help="list usable layouts of a deck")
    p_lay.add_argument("deck")
    p_lay.add_argument("--json", action="store_true")
    p_lay.add_argument("--no-vertical", action="store_true")

    args = parser.parse_args(list(argv) if argv is not None else None)

    try:
        if args.cmd == "skeleton":
            skel = open_skeleton(args.template, args.out, args.size,
                                 fit=args.fit,
                                 font_scale=not args.no_font_scale,
                                 offline=args.offline)
            rows = list_usable_layouts(skel)
            if args.json:
                payload = skel.describe()
                payload["usable_layouts"] = [
                    {k: r[k] for k in ("index", "name", "kind", "kind_label",
                                       "placeholder_count",
                                       "content_placeholders", "suggested_use")}
                    for r in rows]
                print(json.dumps(payload, ensure_ascii=False, indent=2))
            else:
                for line in skel.notes:
                    print(f"  - {line}")
                for line in skel.warnings:
                    print(f"  ! {line}")
                print(f"\n骨架: {skel.path}")
                print(f"页尺寸: {skel.page_size_pt} pt  16:9={skel.is_16_9}  "
                      f"页数={skel.slide_count}")
                _print_layouts(rows)
            return 0

        if args.cmd == "layouts":
            # save_on_exit=False: listing must never rewrite the caller's deck
            session = deck_ops.DeckSession(args.deck, save_on_exit=False)
            with session:
                rows = list_usable_layouts(session,
                                           include_vertical=not args.no_vertical)
                if args.json:
                    print(json.dumps(rows, ensure_ascii=False, indent=2))
                else:
                    _print_layouts(rows)
            return 0
    except ComError as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 1
    finally:
        close_session()
    return 2


if __name__ == "__main__":
    sys.exit(main())
