#!/usr/bin/env python
"""Render a deck to PNGs plus a contact sheet -- the input a visual reviewer needs.

A reviewer subagent cannot ask PowerPoint anything; it can only look at images.
So the builder renders first, hands over a folder plus one contact sheet, and the
reviewer replies with findings keyed by page number.

    python render_pages.py --deck output/x.pptx --out work/x/render
    python render_pages.py --deck output/x.pptx --out work/x/render --sheet-only

Outputs
-------
``<out>/p01.png`` …      one PNG per slide (1600x900 by default)
``<out>/sheet.png``      grid of every page with page numbers burned in
``<out>/index.json``     slide count + file list (machine-readable handoff)
"""
from __future__ import annotations

import argparse
import json
import os
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))


def _utf8() -> None:
    for stream in (sys.stdout, sys.stderr):
        enc = (getattr(stream, "encoding", "") or "").lower().replace("-", "")
        if enc != "utf8":
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")  # type: ignore[union-attr]
            except (AttributeError, ValueError):
                pass


def contact_sheet(pngs: list[Path], out: Path, cols: int = 3,
                  cell_w: int = 520) -> Path:
    """Tile the pages into one image with page numbers in the corner."""
    import cv2
    import numpy as np

    if not pngs:
        raise SystemExit("no pages to tile")
    first = cv2.imread(str(pngs[0]))
    if first is None:
        raise SystemExit(f"cannot read {pngs[0]}")
    ratio = cell_w / first.shape[1]
    cell_h = int(first.shape[0] * ratio)
    rows = (len(pngs) + cols - 1) // cols
    # 标签必须画在**图片之外的留白**里。之前画在图上，评审把标号当成了
    # 幻灯片上的页码，报了一条"双页码"的幽灵问题。
    pad = 30
    sheet = np.full((rows * (cell_h + pad) + pad,
                     cols * (cell_w + pad) + pad, 3), 245, np.uint8)
    for i, path in enumerate(pngs):
        img = cv2.imread(str(path))
        if img is None:
            continue
        img = cv2.resize(img, (cell_w, cell_h), interpolation=cv2.INTER_AREA)
        cv2.rectangle(img, (0, 0), (cell_w - 1, cell_h - 1), (200, 200, 200), 1)
        r, c = divmod(i, cols)
        y = pad + r * (cell_h + pad)
        x = pad + c * (cell_w + pad)
        sheet[y:y + cell_h, x:x + cell_w] = img
        # 编号在图片上方的留白里，写 p01 而不是 01，避免被当成页码
        cv2.putText(sheet, f"p{i + 1:02d}", (x, y - 8),
                    cv2.FONT_HERSHEY_SIMPLEX, 0.55, (90, 90, 90), 1, cv2.LINE_AA)
    cv2.imwrite(str(out), sheet)
    return out


def render(deck: Path, out: Path, width: int, height: int) -> list[Path]:
    from ppt_driver import PowerPointDriver

    out.mkdir(parents=True, exist_ok=True)
    pngs: list[Path] = []
    with PowerPointDriver() as drv:
        pres = drv.open(str(deck))
        try:
            n = int(pres.Slides.Count)
            for i in range(1, n + 1):
                png = (out / f"p{i:02d}.png").resolve()
                # PowerPoint resolves relative paths against its own CWD, so a
                # relative path fails with "cannot find ... .png". Always absolute.
                pres.Slides(i).Export(str(png), "PNG", int(width), int(height))
                pngs.append(png)
                print(f"  p{i:02d}.png")
        finally:
            drv.close(pres)
    return pngs


def main(argv: list[str] | None = None) -> int:
    _utf8()
    ap = argparse.ArgumentParser(description="Render a deck for visual review.")
    ap.add_argument("--deck", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--width", type=int, default=1600)
    ap.add_argument("--height", type=int, default=900)
    ap.add_argument("--cols", type=int, default=3)
    ap.add_argument("--sheet-only", action="store_true",
                    help="reuse existing p??.png files (no PowerPoint needed)")
    args = ap.parse_args(argv)

    deck = Path(args.deck)
    out = Path(args.out)
    if not deck.is_file():
        print(f"ERROR: no such deck: {deck}", file=sys.stderr)
        return 2

    if args.sheet_only:
        pngs = sorted(out.glob("p[0-9][0-9].png"))
        if not pngs:
            print(f"ERROR: no p??.png in {out}", file=sys.stderr)
            return 2
    else:
        pngs = render(deck, out, args.width, args.height)

    sheet = contact_sheet(pngs, out / "sheet.png", cols=args.cols)
    import hashlib
    import time as _t
    try:
        digest = hashlib.sha256(deck.read_bytes()).hexdigest()[:16]
    except OSError:
        digest = "unreadable"
    index = {
        "deck": str(deck),
        "deck_sha256_16": digest,
        "rendered_at": _t.strftime("%Y-%m-%d %H:%M:%S"),
        "pages": len(pngs),
        "png": [str(p) for p in pngs],
        "sheet": str(sheet),
    }
    (out / "index.json").write_text(json.dumps(index, ensure_ascii=False, indent=2),
                                    encoding="utf-8")
    print(f"\n{len(pngs)} page(s) -> {out}")
    print(f"contact sheet: {sheet}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
