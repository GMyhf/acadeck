#!/usr/bin/env python
"""Freeze a deck into a JSON snapshot: one record per shape, per slide.

Why this exists
---------------
The user edits ``work/deck.pptx`` in PowerPoint between rounds, and the read-back
protocol (``references/19-diff-and-history.md``) needs a *baseline* to compare
against. Keeping the old ``.pptx`` around is both heavy and useless as a
baseline: PowerPoint re-serialises ids and timestamps on every save, so two
byte-different packages can be semantically identical (measured: 22/53 parts
differ between two identical builds).

A snapshot is the git-blob equivalent for a deck: a small text file that records
what each slide held. ``diff_deck.py`` compares two of them -- which also means
the baseline can live in the repo (or in ``work/<p>/``) without carrying a copy
of the deck.

This reads the package's XML directly: **no PowerPoint, no COM**, works on any
machine, and never writes to the deck.

What is recorded
----------------
Per element: ``page / shape_id / name / kind / bbox / text / text_hash /
style_hash / is_placeholder / is_title`` (plus the raw ``style`` keys and
``z``-order).

* ``bbox`` is ``[x, y, w, h]`` in **points**, or ``null`` when the shape has no
  explicit ``a:xfrm`` (a placeholder inheriting its geometry from the layout).
* ``text_hash`` = ``sha1`` of the whitespace-normalised text;
  ``style_hash`` = ``sha1`` of the style dict serialised with sorted keys
  (size / bold / italic / colour / fill / line width / line colour).
  Neither uses Python's ``hash()`` -- that is salted per process and would make
  snapshots from two runs incomparable.
* Deck level: page count, canvas size, file ``sha256`` and generation time.

Both hashes are recorded next to the raw values, so the format stays readable
without recomputing anything.

Usage
-----
    python snapshot_deck.py --deck work/deck.pptx --out work/p08/snap.json
    python snapshot_deck.py --deck work/deck.pptx > snap.json   # JSON on stdout

Exit codes: 0 ok, 2 cannot read the deck.
"""
from __future__ import annotations

import argparse
import hashlib
import json
import re
import sys
import zipfile
from datetime import datetime
from pathlib import Path

from lxml import etree

P = "http://schemas.openxmlformats.org/presentationml/2006/main"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG = "http://schemas.openxmlformats.org/package/2006/relationships"
EMU_PT = 12700.0
DEFAULT_CANVAS = (12192000, 6858000)
SHAPE_TAGS = (f"{{{P}}}sp", f"{{{P}}}pic", f"{{{P}}}graphicFrame",
              f"{{{P}}}grpSp", f"{{{P}}}cxnSp")
SCHEMA = "acadeck.deck-snapshot/1"
STYLE_KEYS = ("size_pt", "bold", "italic", "color", "fill", "line_pt", "line_color")


def _force_utf8_stdout() -> None:
    for stream in (sys.stdout, sys.stderr):
        enc = (getattr(stream, "encoding", "") or "").lower().replace("-", "")
        if enc != "utf8":
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")  # type: ignore[union-attr]
            except (AttributeError, ValueError):
                pass


def _num(value, default: int = 0) -> int:
    try:
        return int(float(value))
    except (TypeError, ValueError):
        return default


def sha1_text(text: str) -> str:
    """Fingerprint of the *content*: runs and paragraphs collapse to one line.

    Whitespace-only repagination (PowerPoint re-wrapping a line) is not a change
    the author made, so it must not show up as one.
    """
    return hashlib.sha1(re.sub(r"\s+", " ", text).strip().encode("utf-8")).hexdigest()


def style_fingerprint(style: dict) -> str:
    payload = json.dumps({k: style.get(k) for k in STYLE_KEYS},
                         ensure_ascii=False, sort_keys=True, separators=(",", ":"))
    return hashlib.sha1(payload.encode("utf-8")).hexdigest()


def file_sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as fh:
        for chunk in iter(lambda: fh.read(1 << 20), b""):
            digest.update(chunk)
    return digest.hexdigest()


def slide_parts(zf: zipfile.ZipFile) -> list[str]:
    """Slide parts in **presentation order**, not filename order.

    "Move slide" in PowerPoint only rewrites ``p:sldIdLst``; the part filenames
    never change. Reading by filename makes a moved page look like it stayed put
    while everything around it changed. Trust ``sldIdLst`` even when it lists
    fewer slides than the package contains: a deleted slide can leave an orphan
    part behind, and falling back to filenames would hide the deletion.
    """
    names = [n for n in zf.namelist() if re.fullmatch(r"ppt/slides/slide\d+\.xml", n)]
    fallback = sorted(names, key=lambda n: int(re.search(r"(\d+)", Path(n).stem).group(1)))  # type: ignore[union-attr]
    try:
        pres = etree.fromstring(zf.read("ppt/presentation.xml"))
        rels = etree.fromstring(zf.read("ppt/_rels/presentation.xml.rels"))
    except (KeyError, etree.XMLSyntaxError):
        return fallback
    target_by_id: dict[str, str] = {}
    for rel in rels.iter(f"{{{PKG}}}Relationship"):
        target = (rel.get("Target") or "").lstrip("/")
        if target and not target.startswith("ppt/"):
            target = "ppt/" + target
        target_by_id[rel.get("Id")] = target
    ordered: list[str] = []
    lst = pres.find(f"{{{P}}}sldIdLst")
    if lst is not None:
        for sid in lst:
            part = target_by_id.get(sid.get(f"{{{R}}}id"), "")
            if part in names:
                ordered.append(part)
    return ordered or fallback


def shape_bbox(el) -> list[float] | None:
    """``[x, y, w, h]`` in points, or ``None`` when geometry is inherited."""
    xfrm = None
    for holder in (f"{{{P}}}spPr", f"{{{P}}}grpSpPr"):
        node = el.find(holder)
        if node is not None:
            xfrm = node.find(f"{{{A}}}xfrm")
            if xfrm is not None:
                break
    if xfrm is None:
        xfrm = el.find(f"{{{P}}}xfrm")          # graphicFrame keeps p:xfrm
    if xfrm is None:
        return None
    off, ext = xfrm.find(f"{{{A}}}off"), xfrm.find(f"{{{A}}}ext")
    if off is None or ext is None:
        return None
    return [round(_num(off.get("x")) / EMU_PT, 2), round(_num(off.get("y")) / EMU_PT, 2),
            round(_num(ext.get("cx")) / EMU_PT, 2), round(_num(ext.get("cy")) / EMU_PT, 2)]


def shape_text(el) -> str:
    """Paragraph-aware text: cells and paragraphs join with a newline."""
    paragraphs = []
    for para in el.iter(f"{{{A}}}p"):
        line = "".join(t.text or "" for t in para.iter(f"{{{A}}}t")).strip()
        if line:
            paragraphs.append(line)
    if not paragraphs:
        return "".join(t.text or "" for t in el.iter(f"{{{A}}}t")).strip()
    return "\n".join(paragraphs)


def _fill_of(sp_pr) -> str:
    if sp_pr is None:
        return "inherit"
    solid = sp_pr.find(f"{{{A}}}solidFill")
    if solid is not None:
        srgb = solid.find(f"{{{A}}}srgbClr")
        if srgb is not None and srgb.get("val"):
            return "solid:" + srgb.get("val").upper()
        scheme = solid.find(f"{{{A}}}schemeClr")
        if scheme is not None:
            return "solid-scheme:" + (scheme.get("val") or "")
        return "solid"
    for tag, name in ((f"{{{A}}}noFill", "none"), (f"{{{A}}}gradFill", "grad"),
                      (f"{{{A}}}blipFill", "blip"), (f"{{{A}}}pattFill", "pattern"),
                      (f"{{{A}}}grpFill", "group")):
        if sp_pr.find(tag) is not None:
            return name
    return "inherit"


def _line_of(sp_pr) -> tuple[float | None, str | None]:
    if sp_pr is None:
        return None, None
    ln = sp_pr.find(f"{{{A}}}ln")
    if ln is None:
        return None, None
    width = None
    if ln.get("w") is not None:
        width = round(_num(ln.get("w")) / EMU_PT, 2)
    color = None
    solid = ln.find(f"{{{A}}}solidFill")
    if solid is not None:
        srgb = solid.find(f"{{{A}}}srgbClr")
        if srgb is not None and srgb.get("val"):
            color = srgb.get("val").upper()
    elif ln.find(f"{{{A}}}noFill") is not None:
        color = "none"
    return width, color


def shape_style(el) -> dict:
    """The five facts the protocol asks for, plus italic and line colour.

    Text attributes are aggregated over all runs of the shape (largest size
    wins, "any bold" counts): a per-run fingerprint would report every
    PowerPoint re-serialisation as a change.
    """
    sp_pr = el.find(f"{{{P}}}spPr")
    sizes = []
    bolds: set[str] = set()
    italics: set[str] = set()
    color = None
    for rpr in el.iter(f"{{{A}}}rPr"):
        if rpr.get("sz"):
            sizes.append(_num(rpr.get("sz")) / 100.0)
        if rpr.get("b") is not None:
            bolds.add(str(rpr.get("b")))
        if rpr.get("i") is not None:
            italics.add(str(rpr.get("i")))
        if color is None:
            solid = rpr.find(f"{{{A}}}solidFill")
            if solid is not None:
                srgb = solid.find(f"{{{A}}}srgbClr")
                if srgb is not None and srgb.get("val"):
                    color = srgb.get("val").upper()
                else:
                    scheme = solid.find(f"{{{A}}}schemeClr")
                    if scheme is not None:
                        color = "scheme:" + (scheme.get("val") or "")
    line_pt, line_color = _line_of(sp_pr)
    return {
        "size_pt": round(max(sizes), 2) if sizes else None,
        "bold": True if "1" in bolds or "true" in bolds else (False if bolds else None),
        "italic": True if "1" in italics or "true" in italics else (False if italics else None),
        "color": color,
        "fill": _fill_of(sp_pr),
        "line_pt": line_pt,
        "line_color": line_color,
    }


def read_slide(zf: zipfile.ZipFile, part: str, page: int) -> dict:
    root = etree.fromstring(zf.read(part))
    sp_tree = root.find(f".//{{{P}}}spTree")
    elements: list[dict] = []
    if sp_tree is not None:
        # Top level only: a shape nested inside a group is not independently
        # selectable in PowerPoint, and its a:xfrm is in the *group's* child
        # coordinate space -- reporting it next to slide-space boxes would make
        # every diff of a grouped slide nonsense.
        z = 0
        for el in sp_tree:
            if el.tag not in SHAPE_TAGS:
                continue
            c_nv = el.find(f".//{{{P}}}cNvPr")
            if c_nv is None:
                continue
            kind = etree.QName(el).localname
            text = shape_text(el)
            style = shape_style(el)
            phs = list(el.iter(f"{{{P}}}ph"))
            ph_type = (phs[0].get("type") or "") if phs else ""
            name = c_nv.get("name") or f"<{kind}#{c_nv.get('id')}>"
            elements.append({
                "page": page,
                "shape_id": _num(c_nv.get("id"), -1),
                "name": name,
                "kind": kind,
                "bbox": shape_bbox(el),
                "text": text,
                "text_hash": sha1_text(text),
                "style": style,
                "style_hash": style_fingerprint(style),
                "is_placeholder": bool(phs),
                "is_title": ph_type.lower() in ("title", "ctrtitle")
                            or name.rstrip().endswith("-title"),
                "z": z,
            })
            z += 1
    return {"page": page, "part": part, "element_count": len(elements),
            "elements": elements}


def snapshot(deck: Path) -> dict:
    with zipfile.ZipFile(deck) as zf:
        parts = slide_parts(zf)
        try:
            pres = etree.fromstring(zf.read("ppt/presentation.xml"))
            sld_sz = pres.find(f"{{{P}}}sldSz")
            canvas = (_num(sld_sz.get("cx"), DEFAULT_CANVAS[0]),
                      _num(sld_sz.get("cy"), DEFAULT_CANVAS[1])) if sld_sz is not None \
                else DEFAULT_CANVAS
        except (KeyError, etree.XMLSyntaxError):
            canvas = DEFAULT_CANVAS
        slides = [read_slide(zf, part, i) for i, part in enumerate(parts, 1)]
    return {
        "schema": SCHEMA,
        "generated_at": datetime.now().astimezone().isoformat(timespec="seconds"),
        "deck": {"path": str(deck), "bytes": deck.stat().st_size,
                 "sha256": file_sha256(deck)},
        "canvas_emu": list(canvas),
        "canvas_pt": [round(canvas[0] / EMU_PT, 2), round(canvas[1] / EMU_PT, 2)],
        "slide_count": len(slides),
        "element_count": sum(s["element_count"] for s in slides),
        "hashes": {"text": "sha1(normalised text)", "style": "sha1(sorted style keys)",
                   "file": "sha256"},
        "slides": slides,
    }


def main(argv: list[str] | None = None) -> int:
    _force_utf8_stdout()
    ap = argparse.ArgumentParser(
        description="Snapshot a .pptx (XML only, no PowerPoint) for diffing.")
    ap.add_argument("--deck", required=True, help="path to the .pptx to read")
    ap.add_argument("--out", help="write the snapshot here (default: stdout)")
    ap.add_argument("--quiet", action="store_true",
                    help="suppress the one-line summary (keeps stdout pure JSON)")
    args = ap.parse_args(argv)

    deck = Path(args.deck)
    if not deck.is_file():
        print(f"ERROR: no such deck: {deck}", file=sys.stderr)
        return 2
    try:
        snap = snapshot(deck)
    except (zipfile.BadZipFile, KeyError, etree.XMLSyntaxError, OSError) as exc:
        print(f"ERROR: cannot read {deck}: {exc}", file=sys.stderr)
        return 2

    payload = json.dumps(snap, ensure_ascii=False, indent=2)
    if args.out:
        out = Path(args.out)
        out.parent.mkdir(parents=True, exist_ok=True)
        out.write_text(payload + "\n", encoding="utf-8")
    else:
        print(payload)
    if not args.quiet:
        where = f" → {args.out}" if args.out else " (stdout)"
        print(f"snapshot: {deck.name}{where} | {snap['slide_count']} 页 / "
              f"{snap['element_count']} 元素 | 画布 "
              f"{snap['canvas_pt'][0]:g}×{snap['canvas_pt'][1]:g} pt | "
              f"sha256 {snap['deck']['sha256'][:12]}…",
              file=sys.stderr if not args.out else sys.stdout)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
