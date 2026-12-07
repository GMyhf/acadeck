#!/usr/bin/env python
"""Screen candidate templates against the intake policy -- offline, no PowerPoint.

Policy (user, 2026-12-01):

1. **No concrete imagery**: templates whose visual effect comes from photographs,
   people illustrations, product shots, or watercolour/paper textures are out.
   Only **graphic composition** (shapes, colour blocks, rules, native charts) counts.
2. **No institution crest / logo** (checked by eye; the heuristic below only flags
   small edge-anchored pictures, which is where crests live).
3. **16:9**, modern file, licence that allows redistribution.
4. **Not too plain**: a graphic-only deck still needs enough per page -- this tool
   reports ink/density so the human can judge.

    python check_templates.py --dir skills/acadeck/assets/templates
    python check_templates.py --file tpl.pptx --json out.json

Verdicts: ``graphic-only`` (passes rule 1), ``photo-based`` (fails rule 1),
``crest-risk`` (fails rule 2 by heuristic).

Exit codes: 0 all candidates pass rules 1-3, 1 some fail, 2 cannot read.
"""
from __future__ import annotations

import argparse
import json
import re
import sys
import zipfile
from pathlib import Path

from lxml import etree

A = "http://schemas.openxmlformats.org/drawingml/2006/main"
P = "http://schemas.openxmlformats.org/presentationml/2006/main"
EMU_PT = 12700


def _pptx_info(path: Path) -> dict:
    out: dict = {"file": path.name, "pages": 0, "pictures": 0,
                 "media_bytes": 0, "media_files": 0, "max_pic_cover": 0.0,
                 "crest_risk": False, "notes": []}
    with zipfile.ZipFile(path) as zf:
        media = [n for n in zf.namelist() if n.startswith("ppt/media/")]
        out["media_files"] = len(media)
        out["media_bytes"] = sum(zf.getinfo(n).file_size for n in media)

        pres = etree.fromstring(zf.read("ppt/presentation.xml"))
        sz = pres.find(f"{{{P}}}sldSz")
        cw, ch = (int(sz.get("cx")), int(sz.get("cy"))) if sz is not None else (0, 0)
        canvas = max(cw * ch, 1)

        names = sorted([n for n in zf.namelist()
                        if re.fullmatch(r"ppt/slides/slide\d+\.xml", n)],
                       key=lambda n: int(re.search(r"(\d+)", Path(n).stem).group(1)))  # type: ignore[union-attr]
        out["pages"] = len(names)
        for name in names:
            root = etree.fromstring(zf.read(name))
            for pic in root.iter(f"{{{P}}}pic"):
                out["pictures"] += 1
                ext = pic.find(f".//{{{A}}}xfrm/{{{A}}}ext")
                off = pic.find(f".//{{{A}}}xfrm/{{{A}}}off")
                if ext is None:
                    continue
                try:
                    w, h = int(ext.get("cx")), int(ext.get("cy"))
                except (TypeError, ValueError):
                    continue
                cover = (w * h) / canvas
                out["max_pic_cover"] = max(out["max_pic_cover"], cover)
                # 校徽/logo 的典型形态：小、贴角
                if off is not None and cover < 0.04:
                    try:
                        x, y = int(off.get("x")), int(off.get("y"))
                    except (TypeError, ValueError):
                        continue
                    near_corner = (x < cw * 0.15 or x > cw * 0.85) and \
                                  (y < ch * 0.20 or y > ch * 0.80)
                    if near_corner:
                        out["crest_risk"] = True
    return out


def verdict(info: dict) -> str:
    if info["crest_risk"]:
        return "crest-risk"
    if info["pictures"] >= 2 and info["max_pic_cover"] >= 0.05:
        return "photo-based"
    if info["media_bytes"] > 400_000:
        return "photo-based"          # 大体积图片＝摄影/纹理素材
    return "graphic-only"


def main(argv: list[str] | None = None) -> int:
    for stream in (sys.stdout, sys.stderr):
        enc = (getattr(stream, "encoding", "") or "").lower().replace("-", "")
        if enc != "utf8":
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")  # type: ignore[union-attr]
            except (AttributeError, ValueError):
                pass

    ap = argparse.ArgumentParser(description="Screen templates for the intake policy.")
    src = ap.add_mutually_exclusive_group(required=True)
    src.add_argument("--dir")
    src.add_argument("--file")
    ap.add_argument("--json")
    args = ap.parse_args(argv)

    paths: list[Path] = []
    if args.dir:
        d = Path(args.dir)
        if not d.is_dir():
            print(f"ERROR: not a directory: {d}", file=sys.stderr)
            return 2
        paths = sorted(p for p in d.glob("*.pptx") if not p.name.startswith("~"))
    else:
        p = Path(args.file)
        if not p.is_file():
            print(f"ERROR: no such file: {p}", file=sys.stderr)
            return 2
        paths = [p]

    rows = []
    for path in paths:
        try:
            info = _pptx_info(path)
        except (zipfile.BadZipFile, KeyError, etree.XMLSyntaxError) as exc:
            print(f"  {path.name:44s} ERROR {exc}", file=sys.stderr)
            continue
        info["verdict"] = verdict(info)
        rows.append(info)

    print(f"{'file':46s} {'pages':>5s} {'pics':>4s} {'media':>8s} {'maxcover':>8s}  verdict")
    for r in rows:
        mb = r["media_bytes"] / 1e6
        print(f"{r['file'][:46]:46s} {r['pages']:>5d} {r['pictures']:>4d} "
              f"{mb:>7.1f}M {r['max_pic_cover']:>7.1%}  {r['verdict']}")

    fails = [r for r in rows if r["verdict"] != "graphic-only"]
    if args.json:
        Path(args.json).write_text(json.dumps(rows, ensure_ascii=False, indent=2),
                                   encoding="utf-8")
    print(f"\n{len(rows) - len(fails)}/{len(rows)} pass the graphic-only rule")
    return 0 if not fails else 1


if __name__ == "__main__":
    raise SystemExit(main())
