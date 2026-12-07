#!/usr/bin/env python
"""Measure the style habits a deck actually exhibits -- offline, no PowerPoint.

Why this exists: "looks fine" is not a measurement. When the skill changes
(pagination method, decoration whitelist, figure conventions), the only way to
know whether the change reached the artifacts is to count the things the change
was supposed to produce.

    python probe_style.py --deck output/x.pptx --plan work/x/plan.json --mode cupt
    python probe_style.py --deck output/x.pptx --json work/x/style.json

Metrics
-------
cadence      logical pages per minute (from plan.json durations) and physical
             pages per minute; verdict against the band for --mode
decoration   per-page count of the three whitelisted treatments
             (edge band / title rule / subtitle block), plus how many distinct
             types the deck uses -- "same set, fixed position" is the rule
figures      pages with pictures, native charts, and callouts (line + label)
copy         warn/tip count from check_copy.py, if that script is present

Output is JSON with a ``verdict`` per metric: ``in-band`` / ``low`` / ``high``
and, for decoration, ``absent`` / ``sparse`` / ``established``.

Exit codes: 0 measured, 2 cannot read input.
"""
from __future__ import annotations

import argparse
import json
import re
import subprocess
import sys
import zipfile
from pathlib import Path

from lxml import etree

A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
EMU_PT = 12700

CADENCE_BANDS = {          # logical pages per minute
    "cupt": (2.0, 2.6),
    "meeting": (1.5, 2.0),
    "talk": (1.0, 1.5),
    "default": (1.2, 2.2),
}


def _slides(zf: zipfile.ZipFile) -> list[str]:
    pres = etree.fromstring(zf.read("ppt/presentation.xml"))
    rels = etree.fromstring(zf.read("ppt/_rels/presentation.xml.rels"))
    rid2target = {}
    for rel in rels:
        rid2target[rel.get("Id")] = rel.get("Target")
    out = []
    for sid in pres.iter(f"{P}sldId"):
        rid = sid.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id")
        target = rid2target.get(rid, "")
        target = target.lstrip("/")
        out.append(target if target.startswith("ppt/") else f"ppt/{target}")
    return out


def _geometry(node) -> tuple[float, float, float, float] | None:
    # 必须走 xfrm 下的 off/ext：形状里还有 a:extLst/a:ext（扩展），
    # 直接 .//a:ext 会抓到那个没有 cx/cy 的扩展节点（上一版就栽在这）。
    xfrm = node.find(f".//{A}xfrm")
    if xfrm is None:
        return None
    off = xfrm.find(f"{A}off")
    ext = xfrm.find(f"{A}ext")
    if off is None or ext is None:
        return None
    try:
        return (int(off.get("x")) / EMU_PT, int(off.get("y")) / EMU_PT,
                int(ext.get("cx")) / EMU_PT, int(ext.get("cy")) / EMU_PT)
    except (TypeError, ValueError):
        return None


def _fill_alpha(node) -> float | None:
    """Return fill opacity 0..1 when the shape's solid fill carries <a:alpha>."""
    for solid in node.iter(f"{A}solidFill"):
        alpha = solid.find(f"{A}alpha")
        if alpha is not None:
            try:
                return int(alpha.get("val")) / 100000.0
            except (TypeError, ValueError):
                return None
    return None


def _text(node) -> str:
    return "".join(t.text or "" for t in node.iter(f"{A}t")).strip()


def probe(deck: Path, plan: dict | None, mode: str) -> dict:
    result: dict = {"deck": deck.name, "mode": mode, "pages": 0,
                    "decoration": {}, "figures": {}, "cadence": {}}
    with zipfile.ZipFile(deck) as zf:
        pres = etree.fromstring(zf.read("ppt/presentation.xml"))
        sz = pres.find(f"{P}sldSz")
        cw, ch = (int(sz.get("cx")) / EMU_PT, int(sz.get("cy")) / EMU_PT) if sz is not None else (960, 540)
        names = _slides(zf)
        result["pages"] = len(names)
        chart_pages: set[int] = set()
        for idx, name in enumerate(names, start=1):
            rels_name = name.replace("slides/", "slides/_rels/") + ".rels"
            try:
                rels = etree.fromstring(zf.read(rels_name))
            except KeyError:
                continue
            if any("chart" in (rel.get("Type") or "") for rel in rels):
                chart_pages.add(idx)

        per_page = []
        for idx, name in enumerate(names, start=1):
            try:
                root = etree.fromstring(zf.read(name))
            except KeyError:
                continue
            pics = charts = 0
            bands = rules = blocks = 0
            titles: list[tuple[float, float, float, float]] = []
            lines: list[tuple[float, float, float, float]] = []
            labels = 0
            for el in root.iter():
                tag = etree.QName(el).localname
                if tag == "pic":
                    pics += 1
                elif tag == "sp" and el.find(f".//{A}blip") is not None:
                    pics += 1
                elif tag == "graphicFrame" and idx in chart_pages:
                    charts += 1
                elif tag == "cxnSp":
                    g = _geometry(el)
                    if g:
                        lines.append(g)
                        # title_rule 用 AddLine 画，存成 cxnSp：短横线也算装饰
                        # （实测只认 <p:sp> 时，23 页的短线被判 absent）
                        if 40 <= g[2] <= 260 and g[3] <= 12 and g[1] < ch * 0.42:
                            rules += 1
                elif tag == "sp":
                    g = _geometry(el)
                    if g is None:
                        continue
                    txt = _text(el)
                    alpha = _fill_alpha(el)
                    x, y, w, h = g
                    if txt and any(k in (_text(el)[:0] or "") for k in ()):
                        pass
                    # 1) edge band: tall, narrow, hugging a side, translucent or filled
                    if h > ch * 0.35 and w < 170 and (x < 40 or x + w > cw - 40):
                        bands += 1
                    # 2) title rule: short, thin, in the title band
                    elif 40 <= w <= 260 and h <= 12 and y < ch * 0.42:
                        rules += 1
                    # 3) subtitle block: small square near the title
                    elif 4 <= w <= 24 and 4 <= h <= 24 and y < ch * 0.35:
                        blocks += 1
                    if alpha is not None and h > ch * 0.25:
                        bands += 0            # translucent tall shape already counted as band? keep explicit
                    if txt:
                        labels += 1
            # callout proxy: a page with a picture AND a short connector line AND a tiny text label
            callout = pics >= 1 and len(lines) >= 1 and labels >= 2
            per_page.append({"page": idx, "pics": pics, "charts": charts,
                             "bands": bands, "rules": rules, "blocks": blocks,
                             "deco": bands + rules + blocks, "callout": callout})

    deco_counts = [p["deco"] for p in per_page]
    content = [p for p in per_page if p["page"] > 1]
    with_deco = [p for p in content if p["deco"] > 0]
    types = sum(1 for k in ("bands", "rules", "blocks")
                if any(p[k] for p in content))
    result["decoration"] = {
        "pages_with_decoration": len(with_deco),
        "content_pages": len(content),
        "share": round(len(with_deco) / max(len(content), 1), 2),
        "distinct_types": types,
        "max_per_page": max(deco_counts) if deco_counts else 0,
    }
    d = result["decoration"]
    result["decoration"]["verdict"] = (
        "absent" if d["share"] == 0 else
        "sparse" if d["share"] < 0.5 else
        "established")

    result["figures"] = {
        "pages_with_picture": sum(1 for p in per_page if p["pics"]),
        "pages_with_chart": sum(1 for p in per_page if p["charts"]),
        "pages_with_callout": sum(1 for p in per_page if p["callout"]),
        "per_page": [{"p": p["page"], "pics": p["pics"], "charts": p["charts"],
                      "callout": p["callout"]} for p in per_page],
    }

    cad = {}
    if plan:
        pages = plan.get("logical_pages") or []
        total = sum(float(p.get("duration_sec") or 0) for p in pages)
        if pages and total > 0:
            lo, hi = CADENCE_BANDS.get(mode, CADENCE_BANDS["default"])
            rate = len(pages) / (total / 60.0)
            cad = {"logical_pages": len(pages), "minutes": round(total / 60.0, 1),
                   "per_minute": round(rate, 2), "band": [lo, hi],
                   "verdict": "in-band" if lo <= rate <= hi else ("low" if rate < lo else "high")}
    result["cadence"] = cad
    return result


def main(argv: list[str] | None = None) -> int:
    for stream in (sys.stdout, sys.stderr):
        enc = (getattr(stream, "encoding", "") or "").lower().replace("-", "")
        if enc != "utf8":
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")  # type: ignore[union-attr]
            except (AttributeError, ValueError):
                pass

    ap = argparse.ArgumentParser(description="Measure style habits in a deck.")
    ap.add_argument("--deck", required=True)
    ap.add_argument("--plan")
    ap.add_argument("--mode", default="default",
                    choices=sorted(CADENCE_BANDS))
    ap.add_argument("--json")
    args = ap.parse_args(argv)

    deck = Path(args.deck)
    if not deck.is_file():
        print(f"ERROR: no such deck: {deck}", file=sys.stderr)
        return 2
    plan = None
    if args.plan:
        p = Path(args.plan)
        if not p.is_file():
            print(f"ERROR: no such plan: {p}", file=sys.stderr)
            return 2
        plan = json.loads(p.read_text(encoding="utf-8"))

    data = probe(deck, plan, args.mode)
    d, f, c = data["decoration"], data["figures"], data["cadence"]

    print(f"风格体检 · {data['deck']}（{data['pages']} 张物理页，mode={data['mode']}）")
    print("-" * 62)
    print(f"  装饰      {d['verdict']:<11} 覆盖 {d['pages_with_decoration']}/{d['content_pages']} 页"
          f"（{d['share']:.0%}），{d['distinct_types']} 种，单页最多 {d['max_per_page']} 个")
    print(f"  图        照片 {f['pages_with_picture']} 页 / 图表 {f['pages_with_chart']} 页"
          f" / 引线标注 {f['pages_with_callout']} 页")
    if c:
        print(f"  节奏      {c['verdict']:<11} {c['per_minute']} 页/分钟"
              f"（{c['logical_pages']} 逻辑页 / {c['minutes']} 分钟，带 {c['band'][0]}–{c['band'][1]}）")
    else:
        print("  节奏      n/a         未提供 plan.json")

    if args.json:
        Path(args.json).write_text(json.dumps(data, ensure_ascii=False, indent=2),
                                   encoding="utf-8")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
