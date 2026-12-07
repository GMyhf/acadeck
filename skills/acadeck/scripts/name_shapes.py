#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""Give default-named shapes a legal, stable name -- through PowerPoint (COM).

Why this matters
----------------
Morph pairs two shapes **by name**.  A shape left as "文本框 4" therefore:

* cannot be carried across pages on purpose;
* can be paired *by accident* with an unrelated "文本框 4" on the next page;
* makes every diff report unreadable, because renamed-by-default shapes look
  like a delete + an add.

The convention (`02-naming-and-conventions.md`) is: ``!!k-`` for morph carriers,
``!!scene-`` for staged scene parts, ``#s<N>-`` for page-local elements,
``deco-`` for decoration.  Placeholders are exempt -- their identity is the
placeholder type, and PowerPoint owns their names.

Normal path: COM (``Shape.Name``)
---------------------------------
Renaming is a **property write**, not a package rewrite: ``Shape.Name`` sets
``p:cNvPr/@name`` through the server, so relationships, shape ids, content types
and thumbnails cannot fall out of sync, and no "repair" prompt can appear.
Measured 2026-12-06: the new name survives save + close + reopen, and morph
pairs on it.  A dry run only *reads* names (still through COM, so it sees the
live deck even while PowerPoint has it open).

``--offline``: rescue only
--------------------------
The original implementation rewrote the zip (``p:cNvPr/@name`` surgery).  It is
kept for the two cases COM cannot serve -- a file locked by something other than
PowerPoint, or a machine where PowerPoint will not start -- and is **not** the
normal path.  Per the skill's rule ("what COM can do, no XML rewriting"), do not
reach for it because it is convenient.

Usage
-----
    python name_shapes.py deck.pptx                     # dry run (default)
    python name_shapes.py deck.pptx --apply             # COM: rename + save
    python name_shapes.py deck.pptx --apply --slug-from-text
    python name_shapes.py deck.pptx --apply --offline   # rescue: XML surgery

Exit codes: 0 ok, 1 nothing to rename / problems, 2 cannot read / no PowerPoint.
"""
from __future__ import annotations

import argparse
import json
import os
import re
import shutil
import sys
import tempfile
import zipfile
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Sequence, Tuple

LEGAL = re.compile(r"^(?:!!k-|!!scene-|#s(?:\d+)?-|deco-)")

#: a text-less shape covering >= this share of the canvas is a background plate
PLATE_AREA = 0.18

_HERE = os.path.dirname(os.path.abspath(__file__))
if _HERE not in sys.path:
    sys.path.insert(0, _HERE)


def _force_utf8_stdout() -> None:
    for stream in (sys.stdout, sys.stderr):
        enc = (getattr(stream, "encoding", "") or "").lower().replace("-", "")
        if enc != "utf8":
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")  # type: ignore[union-attr]
            except (AttributeError, ValueError):
                pass


# --------------------------------------------------------------------------- #
# policy: which shapes get which names (engine-independent)
# --------------------------------------------------------------------------- #
@dataclass
class Item:
    """One shape as the naming policy sees it (filled by COM *or* by XML)."""

    name: str
    kind: str                 # pic / table / line / group / chart / auto
    has_text: bool = False
    text: str = ""
    area_ratio: float = 0.0   # shape area / canvas area
    is_placeholder: bool = False


def slug(text: str, limit: int = 10) -> str:
    text = re.sub(r"\s+", "", text or "")
    keep = "".join(ch for ch in text if ch.isalnum() or "\u4e00" <= ch <= "\u9fff")
    return keep[:limit] or "shape"


def plan_page(items: Sequence[Item], page: int, slug_from_text: bool,
              taken: Optional[Iterable[str]] = None
              ) -> Tuple[List[Tuple[str, str]], List[str]]:
    """Return ``(changes, duplicates)`` for one page.

    ``changes`` is ``[(old_name, new_name)]`` in shape order; shapes that are
    placeholders or already legal are left alone.  A text-less plate (>=18 % of
    the canvas) is named ``deco-plate-...`` so later reviews can tell decoration
    from content -- otherwise a cover plate reads as a missing picture.

    ``duplicates`` lists old names that occur more than once on this page: a
    name-keyed mapping cannot address them separately, so they are skipped and
    reported for a manual fix instead of being silently merged.
    """
    used = set(taken or ())
    changes: List[Tuple[str, str]] = []
    duplicates: List[str] = []
    seen_old: set = set()
    counter = 0
    for it in items:
        if it.is_placeholder or LEGAL.match(it.name or ""):
            continue
        if it.name in seen_old:
            if it.name not in duplicates:
                duplicates.append(it.name)
            continue
        seen_old.add(it.name)
        counter += 1
        if not it.has_text and it.area_ratio >= PLATE_AREA:
            new = f"deco-plate-p{page}-{counter}"
        elif slug_from_text and it.text.strip():
            new = f"#s{page}-{slug(it.text)}-{counter}"
        else:
            new = f"#s{page}-{it.kind}-{counter}"
        base, suffix = new, 2
        while new in used:
            new = f"{base}-{suffix}"
            suffix += 1
        used.add(new)
        changes.append((it.name, new))
    return changes, duplicates


# --------------------------------------------------------------------------- #
# COM engine (normal path)
# --------------------------------------------------------------------------- #
_KIND_BY_TYPE = {
    1: "auto",        # msoAutoShape
    2: "auto",        # msoCallout
    3: "chart",       # msoChart
    6: "group",       # msoGroup
    9: "line",        # msoLine (connectors too)
    13: "pic",        # msoPicture
    19: "table",      # msoTable
    17: "auto",       # msoTextBox -- kept as "auto" so both engines agree
    24: "smartart",   # msoSmartArt
    28: "model3d",    # msoIgxGraphic / 3D model on 16.x
}


def _com_items(shapes: Any, canvas: Tuple[float, float],
               out: Optional[List[Item]] = None,
               depth: int = 0) -> List[Item]:
    """Flatten a ``Shapes`` collection (groups included) into :class:`Item`.

    ``canvas`` is ``(width_pt, height_pt)`` read from ``PageSetup`` -- passing it
    in keeps the policy identical to the XML engine, where the canvas comes from
    ``p:sldSz`` (EMU).  ``Shapes.Parent`` is the slide, not the presentation, so
    it cannot be used to reach ``PageSetup``.
    """
    out = [] if out is None else out
    try:
        count = int(shapes.Count)
    except Exception:                            # noqa: BLE001
        return out
    for index in range(1, count + 1):
        shape = shapes(index)
        try:
            name = str(shape.Name)
        except Exception:                        # noqa: BLE001
            continue
        try:
            kind = _KIND_BY_TYPE.get(int(shape.Type), "auto")
            is_placeholder = int(shape.Type) == 14           # msoPlaceholder
        except Exception:                        # noqa: BLE001
            kind, is_placeholder = "auto", False
        text, has_text = "", False
        try:
            frame = shape.TextFrame
            if bool(shape.HasTextFrame) and bool(frame.HasText):
                text = str(frame.TextRange.Text or "")
                has_text = bool(text.strip())
        except Exception:                        # noqa: BLE001 - no text frame
            pass
        ratio = 0.0
        try:
            canvas_w, canvas_h = float(canvas[0]), float(canvas[1])
            if canvas_w > 0 and canvas_h > 0:
                ratio = max(0.0, (float(shape.Width) * float(shape.Height))
                            / (canvas_w * canvas_h))
        except Exception:                        # noqa: BLE001
            ratio = 0.0
        out.append(Item(name=name, kind=kind, has_text=has_text, text=text,
                        area_ratio=ratio, is_placeholder=is_placeholder))
        if kind == "group" and depth < 4:
            try:
                _com_items(shape.GroupItems, canvas, out, depth + 1)
            except Exception:                    # noqa: BLE001
                pass
    return out


def rename_via_com(deck: Path, *, apply: bool, slug_from_text: bool,
                   log: Optional[List[str]] = None
                   ) -> Tuple[int, List[Dict[str, Any]]]:
    """Dry-run or apply the rename through PowerPoint. Returns ``(total, report)``."""
    from ppt_driver import ComError, PowerPointDriver, SaveFormat

    log = log if log is not None else []
    total = 0
    report: List[Dict[str, Any]] = []
    # A dry run must not queue behind a build session that holds the lease: it
    # only reads.  --apply takes the lease, because writing during someone else's
    # build is exactly what the lease exists to prevent.
    with PowerPointDriver(lease=apply) as drv:
        try:
            open_before = {os.path.normcase(d.get("path", ""))
                           for d in drv.open_decks()}
        except Exception:                        # noqa: BLE001
            open_before = set()
        pres = drv.open(str(deck), read_only=not apply)
        borrowed = os.path.normcase(os.path.abspath(str(pres.FullName))) in open_before
        try:
            canvas = (float(pres.PageSetup.SlideWidth),
                      float(pres.PageSetup.SlideHeight))
            for page in range(1, int(pres.Slides.Count) + 1):
                slide = pres.Slides(page)
                items = _com_items(slide.Shapes, canvas)
                changes, duplicates = plan_page(
                    items, page, slug_from_text, {i.name for i in items})
                if duplicates:
                    log.append(f"p{page}: 跳过重名 {duplicates!r}（按名无法区分，"
                               f"请手工改）")
                if not changes:
                    continue
                total += len(changes)
                report.append({"page": page, "renamed": len(changes),
                               "sample": changes[:3]})
                if apply:
                    applied = drv.rename_shapes(slide, dict(changes))
                    if len(applied) != len(changes):
                        log.append(
                            f"p{page}: 计划改 {len(changes)} 个，实际只改到 "
                            f"{len(applied)} 个（有形状在读取后消失？）")
            if apply and total:
                drv.save(pres, str(deck), SaveFormat.PPTX)
        finally:
            # Only close the deck this run opened: if it was already open it may
            # be the caller's unsaved work, and closing it would discard that.
            if not borrowed:
                PowerPointDriver.close(pres)
    return total, report


# --------------------------------------------------------------------------- #
# XML engine (offline rescue only)
# --------------------------------------------------------------------------- #
PKG = "http://schemas.openxmlformats.org/package/2006/relationships"
P = "http://schemas.openxmlformats.org/presentationml/2006/main"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def _etree():
    from lxml import etree
    return etree


def slide_parts(zf: zipfile.ZipFile) -> List[str]:
    """Slide parts in *presentation* order (falls back to part-name order)."""
    etree = _etree()
    names = [n for n in zf.namelist() if re.fullmatch(r"ppt/slides/slide\d+\.xml", n)]
    fallback = sorted(names, key=lambda n: int(re.search(r"(\d+)", Path(n).stem).group(1)))  # type: ignore[union-attr]
    try:
        pres = etree.fromstring(zf.read("ppt/presentation.xml"))
        rels = etree.fromstring(zf.read("ppt/_rels/presentation.xml.rels"))
    except (KeyError, etree.XMLSyntaxError):
        return fallback
    tgt = {}
    for rel in rels.iter(f"{{{PKG}}}Relationship"):
        t = (rel.get("Target") or "").lstrip("/")
        tgt[rel.get("Id")] = t if t.startswith("ppt/") else "ppt/" + t
    out = []
    lst = pres.find(f"{{{P}}}sldIdLst")
    if lst is not None:
        for sid in lst:
            part = tgt.get(sid.get(f"{{{R}}}id"), "")
            if part in names:
                out.append(part)
    return out or fallback


def _xml_canvas(zf: zipfile.ZipFile) -> Tuple[int, int]:
    etree = _etree()
    try:
        pres = etree.fromstring(zf.read("ppt/presentation.xml"))
        sz = pres.find(f"{{{P}}}sldSz")
        if sz is not None:
            return int(sz.get("cx", 0)), int(sz.get("cy", 0))
    except (KeyError, etree.XMLSyntaxError):
        pass
    return 0, 0


def _xml_items(root: Any, canvas: Tuple[int, int]) -> List[Item]:
    etree = _etree()
    items: List[Item] = []
    canvas_area = canvas[0] * canvas[1]
    kinds = {"sp": "auto", "pic": "pic", "graphicFrame": "table",
             "cxnSp": "line", "grpSp": "group"}
    for tag, kind in kinds.items():
        for el in root.iter(f"{{{P}}}{tag}"):
            c_nv = el.find(f".//{{{P}}}cNvPr")
            if c_nv is None:
                continue
            nv = c_nv.getparent()
            is_placeholder = (nv.find(f"{{{P}}}nvPr/{{{P}}}ph") is not None
                              or nv.find(f"{{{P}}}ph") is not None)
            text = "".join(t.text or "" for t in el.iter(f"{{{A}}}t")).strip()
            ratio = 0.0
            if canvas_area:
                ext = el.find(f".//{{{A}}}xfrm/{{{A}}}ext")
                if ext is not None:
                    ratio = (int(ext.get("cx", 0)) * int(ext.get("cy", 0))
                             / canvas_area)
            items.append(Item(name=c_nv.get("name") or "", kind=kind,
                              has_text=bool(text), text=text,
                              area_ratio=ratio, is_placeholder=is_placeholder))
    return items


def rename_via_xml(deck: Path, *, apply: bool, slug_from_text: bool,
                   log: Optional[List[str]] = None
                   ) -> Tuple[int, List[Dict[str, Any]]]:
    """Offline rescue: rewrite ``p:cNvPr/@name`` in the package."""
    etree = _etree()
    log = log if log is not None else []
    total = 0
    report: List[Dict[str, Any]] = []
    with zipfile.ZipFile(deck) as zin:
        parts = slide_parts(zin)
        canvas = _xml_canvas(zin)
        if not apply:
            for page, part in enumerate(parts, 1):
                root = etree.fromstring(zin.read(part))
                items = _xml_items(root, canvas)
                changes, duplicates = plan_page(
                    items, page, slug_from_text, {i.name for i in items})
                if duplicates:
                    log.append(f"p{page}: 跳过重名 {duplicates!r}")
                if changes:
                    total += len(changes)
                    report.append({"page": page, "renamed": len(changes),
                                   "sample": changes[:3]})
            return total, report

        tmp = Path(tempfile.mkdtemp(prefix="rename_")) / deck.name
        changed_any = False
        try:
            with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
                for item in zin.infolist():
                    data = zin.read(item.filename)
                    if item.filename in parts:
                        page = parts.index(item.filename) + 1
                        root = etree.fromstring(data)
                        items = _xml_items(root, canvas)
                        changes, duplicates = plan_page(
                            items, page, slug_from_text, {i.name for i in items})
                        if duplicates:
                            log.append(f"p{page}: 跳过重名 {duplicates!r}")
                        if changes:
                            total += len(changes)
                            changed_any = True
                            report.append({"page": page, "renamed": len(changes),
                                           "sample": changes[:3]})
                            new_by_old = dict(changes)
                            for tag in ("sp", "pic", "graphicFrame", "cxnSp", "grpSp"):
                                for el in root.iter(f"{{{P}}}{tag}"):
                                    c_nv = el.find(f".//{{{P}}}cNvPr")
                                    if c_nv is None:
                                        continue
                                    old = c_nv.get("name") or ""
                                    if old in new_by_old:
                                        c_nv.set("name", new_by_old[old])
                                        del new_by_old[old]
                            data = etree.tostring(root, xml_declaration=True,
                                                  encoding="UTF-8", standalone=True)
                    zout.writestr(item, data)
            if changed_any:
                shutil.move(str(tmp), str(deck))
            else:
                tmp.unlink(missing_ok=True)
        finally:
            if tmp.exists():
                tmp.unlink(missing_ok=True)
    return total, report


# --------------------------------------------------------------------------- #
# CLI
# --------------------------------------------------------------------------- #
def main(argv: Optional[Sequence[str]] = None) -> int:
    _force_utf8_stdout()
    ap = argparse.ArgumentParser(
        description="Rename default-named shapes (COM via Shape.Name; "
                    "--offline = XML rescue).")
    ap.add_argument("deck")
    ap.add_argument("--apply", action="store_true",
                    help="write changes (default: dry run)")
    ap.add_argument("--slug-from-text", action="store_true",
                    help="use the shape's first words in the new name")
    ap.add_argument("--offline", action="store_true",
                    help="rescue mode: rewrite the package XML without PowerPoint")
    ap.add_argument("--json")
    args = ap.parse_args(argv)

    path = Path(args.deck)
    if not path.is_file():
        print(f"ERROR: {path} not found", file=sys.stderr)
        return 2

    log: List[str] = []
    try:
        if args.offline:
            total, report = rename_via_xml(path, apply=args.apply,
                                           slug_from_text=args.slug_from_text,
                                           log=log)
        else:
            total, report = rename_via_com(path, apply=args.apply,
                                           slug_from_text=args.slug_from_text,
                                           log=log)
    except zipfile.BadZipFile as exc:
        print(f"ERROR: cannot read {path}: {exc}", file=sys.stderr)
        return 2
    except Exception as exc:                     # noqa: BLE001
        # No PowerPoint (or a broken file): say which, so selfcheck can fall
        # back to --offline instead of reporting a naming failure.
        print(f"ERROR: COM rename unavailable: {type(exc).__name__}: {exc}",
              file=sys.stderr)
        return 2

    for line in log:
        print(f"  ! {line}")
    if args.apply:
        print(f"renamed {total} shape(s) in {path.name}")
    else:
        print(f"[dry run] {total} shape(s) would be renamed in {path.name}")
    for row in report[:12]:
        sample = ", ".join(f"{a!r}->{b!r}" for a, b in row["sample"])
        print(f"  p{row['page']}: {row['renamed']}  ({sample})")
    if len(report) > 12:
        print(f"  … {len(report) - 12} more pages")

    if args.json:
        Path(args.json).write_text(json.dumps(report, ensure_ascii=False, indent=2),
                                   encoding="utf-8")
        print(f"json: {args.json}")
    return 0 if total else 1


if __name__ == "__main__":
    raise SystemExit(main())
