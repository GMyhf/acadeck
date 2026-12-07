#!/usr/bin/env python
"""Measure design thresholds on a *real* deck instead of guessing them.

The video study gave direction but almost no numbers ("body should be big"),
so the skill shipped eight thresholds that were **derived**, not measured. This
tool measures them on a reference deck that a human actually shipped, so each
threshold can be anchored to evidence:

    参考件实测值  ->  采用的阈值  ->  理由

Metrics
-------
1. ``body_pt``        body text size distribution (min / p10 / median)
2. ``caption_pt``     smallest text (captions, axis labels, footnotes)
3. ``margin_pt``      distance of content from each edge
4. ``coverage``       bounding box of content / canvas
5. ``colours``        distinct non-grey colour families per slide
6. ``fonts``          distinct typefaces in use
7. ``anim_steps``     animations per slide
8. ``transition_ms``  transition durations actually used
9. ``image_dpi``      effective DPI of embedded pictures

Usage
-----
    python calibrate_thresholds.py "pt(1).pptx" --json calib.json
    python calibrate_thresholds.py deck.pptx --md calib.md

Exit codes: 0 ok, 2 cannot read.
"""
from __future__ import annotations

import argparse
import json
import re
import statistics
import sys
import zipfile
from pathlib import Path

from lxml import etree

P = "http://schemas.openxmlformats.org/presentationml/2006/main"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG = "http://schemas.openxmlformats.org/package/2006/relationships"
EMU_PT = 12700


def _force_utf8_stdout() -> None:
    for stream in (sys.stdout, sys.stderr):
        enc = (getattr(stream, "encoding", "") or "").lower().replace("-", "")
        if enc != "utf8":
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")  # type: ignore[union-attr]
            except (AttributeError, ValueError):
                pass


def slide_parts(zf: zipfile.ZipFile) -> list[str]:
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


def colour_families(hexes: set[str], min_sat: float = 0.12, bucket: int = 40) -> set[str]:
    import colorsys
    fams: set[str] = set()
    for h in hexes:
        h = h.lstrip("#")
        if len(h) != 6:
            continue
        try:
            r, g, b = (int(h[i:i + 2], 16) / 255.0 for i in (0, 2, 4))
        except ValueError:
            continue
        hh, ll, ss = colorsys.rgb_to_hls(r, g, b)
        if ss < min_sat or ll < 0.06 or ll > 0.97:
            continue
        fams.add(f"h{int(hh * 360) // bucket * bucket:03d}")
    return fams


def main(argv: list[str] | None = None) -> int:
    _force_utf8_stdout()
    ap = argparse.ArgumentParser(description="Measure design thresholds on a real deck.")
    ap.add_argument("deck")
    ap.add_argument("--json")
    ap.add_argument("--md")
    args = ap.parse_args(argv)

    path = Path(args.deck)
    if not path.is_file():
        print(f"ERROR: {path} not found", file=sys.stderr)
        return 2

    try:
        zf = zipfile.ZipFile(path)
    except zipfile.BadZipFile as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 2

    body_sizes: list[float] = []
    all_sizes: list[float] = []
    margins: list[float] = []
    coverages: list[float] = []
    colours: list[int] = []
    fonts: set[str] = set()
    anim_steps: list[int] = []
    transitions: list[int] = []
    dpi_samples: list[float] = []

    with zf:
        pres = etree.fromstring(zf.read("ppt/presentation.xml"))
        sz = pres.find(f"{{{P}}}sldSz")
        cw, ch = (int(sz.get("cx", 0)), int(sz.get("cy", 0))) if sz is not None else (0, 0)
        parts = slide_parts(zf)
        media = {n: zf.read(n) for n in zf.namelist() if n.startswith("ppt/media/")}

        for part in parts:
            root = etree.fromstring(zf.read(part))
            xs, ys, x2s, y2s = [], [], [], []
            slide_colours: set[str] = set()
            for el in root.iter():
                kind = etree.QName(el).localname
                if kind not in ("sp", "pic", "graphicFrame"):
                    continue
                xfrm = el.find(f".//{{{A}}}xfrm")
                if xfrm is not None:
                    off, ext = xfrm.find(f"{{{A}}}off"), xfrm.find(f"{{{A}}}ext")
                    if off is not None and ext is not None:
                        x, y = int(off.get("x")), int(off.get("y"))
                        w, h = int(ext.get("cx")), int(ext.get("cy"))
                        if w and h:                      # ignore zero-size artefacts
                            xs.append(x); ys.append(y)
                            x2s.append(x + w); y2s.append(y + h)
                    if kind == "pic" and ext is not None:
                        blip = el.find(f".//{{{A}}}blip")
                        rid = blip.get(f"{{{R}}}embed") if blip is not None else None
                        if rid:
                            rels = zf.read(f"ppt/slides/_rels/{Path(part).name}.rels")
                            trels = etree.fromstring(rels)
                            for rel in trels.iter(f"{{{PKG}}}Relationship"):
                                if rel.get("Id") == rid:
                                    target = "ppt/" + (rel.get("Target") or "").replace("../", "")
                                    blob = media.get(target)
                                    w_pt = int(ext.get("cx")) / EMU_PT
                                    if blob and w_pt > 1:
                                        px = _png_width(blob)
                                        if px:
                                            dpi_samples.append(px / (w_pt / 72.0))

                for t in el.iter(f"{{{A}}}t"):
                    if not t.text:
                        continue
                for rpr in el.iter(f"{{{A}}}rPr"):
                    if rpr.get("sz"):
                        size = int(rpr.get("sz")) / 100.0
                        all_sizes.append(size)
                        body_sizes.append(size)
                    for attr in ("latin", "ea"):
                        face = rpr.find(f"{{{A}}}{attr}")
                        if face is not None and face.get("typeface"):
                            fonts.add(face.get("typeface"))
                for clr in el.iter(f"{{{A}}}srgbClr"):
                    v = (clr.get("val") or "").upper()
                    if v:
                        slide_colours.add(v)

            colours.append(len(colour_families(slide_colours)))
            if xs and cw and ch:
                margins.append(min(
                    min(xs) / EMU_PT, min(ys) / EMU_PT,
                    (cw - max(x2s)) / EMU_PT, (ch - max(y2s)) / EMU_PT))
                coverages.append((max(x2s) - min(xs)) * (max(y2s) - min(ys)) / (cw * ch))

            anim_steps.append(len([c for c in root.iter(f"{{{P}}}cTn")
                                   if c.get("presetClass")]))
            tr = root.find(f"{{{P}}}transition")
            if tr is not None:
                spd = tr.get("spd", "")
                transitions.append({"slow": 1000, "med": 750, "fast": 500}.get(spd, 0))

    def pct(vals: list[float], q: float) -> float:
        if not vals:
            return 0.0
        vals = sorted(vals)
        i = min(int(q * (len(vals) - 1)), len(vals) - 1)
        return round(vals[i], 1)

    report = {
        "deck": path.name,
        "slides": len(parts),
        "body_pt": {"min": round(min(all_sizes), 1) if all_sizes else 0,
                    "p10": pct(all_sizes, 0.10),
                    "median": round(statistics.median(all_sizes), 1) if all_sizes else 0},
        "caption_pt": {"min": round(min(all_sizes), 1) if all_sizes else 0},
        "margin_pt": {"min": round(min(margins), 1) if margins else 0,
                      "median": round(statistics.median(margins), 1) if margins else 0},
        "coverage": {"median": round(statistics.median(coverages), 3) if coverages else 0,
                     "max": round(max(coverages), 3) if coverages else 0},
        "colours_per_slide": {"median": round(statistics.median(colours), 1) if colours else 0,
                              "max": max(colours) if colours else 0},
        "fonts": sorted(fonts),
        "anim_steps": {"median": round(statistics.median(anim_steps), 1) if anim_steps else 0,
                       "max": max(anim_steps) if anim_steps else 0},
        "transition_ms": {"max": max(transitions) if transitions else 0,
                          "common": sorted(set(transitions))},
        "image_dpi": {"min": round(min(dpi_samples), 0) if dpi_samples else 0,
                      "median": round(statistics.median(dpi_samples), 0) if dpi_samples else 0},
    }

    print(json.dumps(report, ensure_ascii=False, indent=2))
    if args.json:
        Path(args.json).write_text(json.dumps(report, ensure_ascii=False, indent=2),
                                   encoding="utf-8")
        print(f"json: {args.json}")
    if args.md:
        lines = [f"# 参考件阈值实测 · {report['deck']}", "",
                 f"- 页数：{report['slides']}", ""]
        for k, v in report.items():
            if k in ("deck", "slides"):
                continue
            lines.append(f"- `{k}`: {v}")
        Path(args.md).write_text("\n".join(lines) + "\n", encoding="utf-8")
        print(f"md:   {args.md}")
    return 0


def _png_width(blob: bytes) -> int:
    """Pixel width from a PNG or JPEG header, without decoding the image."""
    if blob[:8] == b"\x89PNG\r\n\x1a\n":
        return int.from_bytes(blob[16:20], "big")
    if blob[:2] == b"\xff\xd8":
        i = 2
        while i < len(blob) - 9:
            if blob[i] != 0xFF:
                i += 1
                continue
            marker = blob[i + 1]
            seg = int.from_bytes(blob[i + 2:i + 4], "big")
            if marker in (0xC0, 0xC1, 0xC2):
                return int.from_bytes(blob[i + 7:i + 9], "big")
            i += 2 + seg
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
