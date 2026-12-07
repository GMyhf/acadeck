#!/usr/bin/env python
"""Offline inspector for a .pptx/.potx template -- no PowerPoint required.

Answers the three questions that decide whether a template is usable at all:

1. Is the page 16:9? (many "academic" templates ship at 5.04x3.78 in)
2. Are there layouts with real placeholders? (a layout with 0 placeholders
   gives you a blank page, not "the look in the preview")
3. Does the master carry decoration? (5/6 templates have an empty first master,
   so the design lives on individual pages, not in the master)

Usage
-----
    python template_scan.py file.pptx
    python template_scan.py .recon/templates/*.pptx --json out.json
    python template_scan.py file.pptx --verdict

Exit codes: 0 ok, 2 cannot read.
"""
from __future__ import annotations

import argparse
import json
import re
import sys
import zipfile
from pathlib import Path

from lxml import etree

P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
EMU_PER_INCH = 914400


def _force_utf8_stdout() -> None:
    for stream in (sys.stdout, sys.stderr):
        enc = (getattr(stream, "encoding", "") or "").lower().replace("-", "")
        if enc != "utf8":
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")  # type: ignore[union-attr]
            except (AttributeError, ValueError):
                pass


def _num(path: str) -> int:
    m = re.search(r"(\d+)", Path(path).stem)
    return int(m.group(1)) if m else 0


def scan(path: Path) -> dict:
    with zipfile.ZipFile(path) as zf:
        names = zf.namelist()
        pres = etree.fromstring(zf.read("ppt/presentation.xml"))
        sz = pres.find(f"{P}sldSz")
        cx, cy = (int(sz.get("cx")), int(sz.get("cy"))) if sz is not None else (0, 0)

        masters = sorted([n for n in names
                          if re.fullmatch(r"ppt/slideMasters/slideMaster\d+\.xml", n)], key=_num)
        layouts = sorted([n for n in names
                          if re.fullmatch(r"ppt/slideLayouts/slideLayout\d+\.xml", n)], key=_num)

        master_info = []
        for m in masters:
            root = etree.fromstring(zf.read(m))
            master_info.append({
                "part": m,
                "shapes": len(list(root.iter(f"{P}sp"))),
                "placeholders": len(list(root.iter(f"{P}ph"))),
            })

        layout_info = []
        for l in layouts:
            root = etree.fromstring(zf.read(l))
            phs = list(root.iter(f"{P}ph"))
            kinds = sorted({ph.get("type", "body") for ph in phs})
            c_sld = root.find(f"{P}cSld")
            name = c_sld.get("name") if c_sld is not None else ""
            layout_info.append({
                "part": l,
                "name": name or Path(l).stem,
                "shapes": len(list(root.iter(f"{P}sp"))),
                "placeholder_count": len(phs),
                "placeholder_types": kinds,
            })

        media = [n for n in names if n.startswith("ppt/media/")]
        has_fonts = any(n.startswith("ppt/fonts/") for n in names)
        slide_count = len([n for n in names if re.fullmatch(r"ppt/slides/slide\d+\.xml", n)])

    ratio = (cx / cy) if cy else 0
    is_16_9 = abs(ratio - 16 / 9) < 0.01
    usable_layouts = [l for l in layout_info if l["placeholder_count"] > 0]

    if usable_layouts and is_16_9:
        verdict = "usable"
    elif usable_layouts:
        verdict = "needs-page-size-normalise"
    elif any(l["shapes"] > 0 for l in layout_info) or any(m["shapes"] > 0 for m in master_info):
        verdict = "reference-only"          # has art but no placeholders
    else:
        verdict = "empty-shell"

    return {
        "file": path.name,
        "bytes": path.stat().st_size,
        "page_in": [round(cx / EMU_PER_INCH, 3), round(cy / EMU_PER_INCH, 3)],
        "is_16_9": is_16_9,
        "aspect": round(ratio, 4) if ratio else None,
        "slides_in_file": slide_count,
        "masters": master_info,
        "layouts": layout_info,
        "usable_layout_count": len(usable_layouts),
        "media": len(media),
        "embedded_fonts": has_fonts,
        "verdict": verdict,
    }


def main(argv: list[str] | None = None) -> int:
    _force_utf8_stdout()
    ap = argparse.ArgumentParser(description="Offline template inspector.")
    ap.add_argument("files", nargs="+")
    ap.add_argument("--json", help="write the scan of all files here")
    ap.add_argument("--verdict", action="store_true", help="one line per file")
    args = ap.parse_args(argv)

    results = []
    for raw in args.files:
        path = Path(raw)
        if not path.is_file():
            print(f"SKIP {path} (not found)", file=sys.stderr)
            continue
        try:
            info = scan(path)
        except Exception as exc:            # noqa: BLE001
            print(f"ERROR {path.name}: {type(exc).__name__}: {exc}", file=sys.stderr)
            continue
        results.append(info)

        if args.verdict:
            print(f"{info['file']:52s} {info['verdict']:28s} "
                  f"{info['page_in'][0]}x{info['page_in'][1]}in  "
                  f"usableLayouts={info['usable_layout_count']}/{len(info['layouts'])}")
        else:
            print(f"\n=== {info['file']} ===")
            print(f"  page   : {info['page_in'][0]}x{info['page_in'][1]} in  "
                  f"16:9={info['is_16_9']}")
            print(f"  slides : {info['slides_in_file']}  media={info['media']}  "
                  f"embedded fonts={info['embedded_fonts']}")
            for m in info["masters"]:
                print(f"  master : {m['part']}  shapes={m['shapes']}  ph={m['placeholders']}")
            for l in info["layouts"]:
                print(f"  layout : {l['name'][:24]:24s} shapes={l['shapes']:>2} "
                      f"ph={l['placeholder_count']}  {l['placeholder_types']}")
            print(f"  verdict: {info['verdict']}")

    if args.json:
        Path(args.json).write_text(json.dumps(results, ensure_ascii=False, indent=2),
                                   encoding="utf-8")
        print(f"\njson: {args.json}")
    return 0 if results else 2


if __name__ == "__main__":
    raise SystemExit(main())
