#!/usr/bin/env python
"""Derive ``plan.json`` from an existing deck (reverse direction).

Why this exists
---------------
``plan.json`` is meant to be written first and the deck built from it. In
practice a deck can drift ahead of its plan (a page gets split, content moves),
and then every page-aligned check breaks: `verify_deck --plan` compares page N
of the plan with page N of the deck, so a one-page offset poisons the report.

This tool rebuilds the plan **from the deck as it actually is**, so the two can be
brought back into agreement. It is a reconciliation aid, not the authoring path:
a derived plan is marked ``"derived_from_deck": true`` and should be reviewed.

Logical pages are recovered from our own rule: **a page number appears only on
the first physical slide of a logical page**.

Usage
-----
    python plan_from_deck.py work/deck.pptx --out work/plan.json
    python plan_from_deck.py work/deck.pptx --out work/plan.json --title "汇报"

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


def slide_order(zf: zipfile.ZipFile) -> list[str]:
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


def _num(v, default=0):
    try:
        return int(float(v))
    except (TypeError, ValueError):
        return default


def read_slide(zf: zipfile.ZipFile, part: str) -> dict:
    root = etree.fromstring(zf.read(part))
    els: list[dict] = []
    has_pagenum = False
    texts: list[tuple[float, str]] = []

    for el in root.iter():
        kind = etree.QName(el).localname
        if kind not in ("sp", "pic", "graphicFrame", "grpSp", "cxnSp"):
            continue
        c_nv = el.find(f".//{{{P}}}cNvPr")
        if c_nv is None:
            continue
        name = c_nv.get("name") or f"<{kind}>"
        # a page number is a FIELD/placeholder, not a shape name (a rename must
        # not change the verdict); see verify_deck.page_number_in
        if el.find(f".//{{{A}}}fld") is not None or el.find(f".//{{{P}}}ph") is not None:
            for fld in el.iter(f"{{{A}}}fld"):
                if (fld.get("type") or "").lower() == "slidenum":
                    has_pagenum = True
            for ph in el.iter(f"{{{P}}}ph"):
                if (ph.get("type") or "").lower() == "sldnum":
                    has_pagenum = True
        xfrm = el.find(f".//{{{A}}}xfrm")
        box = None
        if xfrm is not None:
            off, ext = xfrm.find(f"{{{A}}}off"), xfrm.find(f"{{{A}}}ext")
            if off is not None and ext is not None:
                box = [round(_num(off.get("x")) / EMU_PT, 1), round(_num(off.get("y")) / EMU_PT, 1),
                       round(_num(ext.get("cx")) / EMU_PT, 1), round(_num(ext.get("cy")) / EMU_PT, 1)]
        txt = "".join(t.text or "" for t in el.iter(f"{{{A}}}t")).strip()
        size = 0.0
        for rpr in el.iter(f"{{{A}}}rPr"):
            if rpr.get("sz"):
                size = max(size, int(rpr.get("sz")) / 100.0)
        if txt and size:
            texts.append((size, txt))
        entry = {"name": name, "role": _role_of(kind)}
        if box:
            entry["bbox"] = box
        if txt:
            entry["text"] = txt[:60]
        if size:
            entry["size_pt"] = size
        els.append(entry)

    tr = root.find(f"{{{P}}}transition")
    motion = {"kind": "cut", "reason": "derived: no transition element"}
    if tr is not None:
        kids = [etree.QName(c).localname for c in tr
                if etree.QName(c).localname not in ("sndAc", "extLst")]
        kind = kids[0] if kids else "cut"
        motion = {"kind": "morph" if "morph" in kind else ("fade" if kind == "fade" else "cut"),
                  "reason": f"derived from <p:{kind}/>; confirm what continues"}

    anim = len([c for c in root.iter(f"{{{P}}}cTn") if c.get("presetClass")])
    claim = ""
    if texts:
        claim = max(texts, key=lambda t: t[0])[1][:60]
    return {"elements": els, "shows_page_number": has_pagenum,
            "motion_in": motion, "anim_nodes": anim, "claim": claim}


def _role_of(kind: str) -> str:
    return {"pic": "figure", "graphicFrame": "table", "grpSp": "group",
            "cxnSp": "line"}.get(kind, "shape")


def build(deck: Path, title: str) -> dict:
    with zipfile.ZipFile(deck) as zf:
        parts = slide_order(zf)
        slides = [read_slide(zf, part) for part in parts]

    # a new logical page starts wherever a page number appears
    groups: list[list[dict]] = []
    for sl in slides:
        if sl["shows_page_number"] or not groups:
            groups.append([sl])
        else:
            groups[-1].append(sl)

    legal = re.compile(r"^(?:!!k-|!!scene-|#s(?:\d+)?-|deco-)")
    pages = []
    for gi, group in enumerate(groups, 1):
        pid = f"L{gi}"
        phys = []
        for si, sl in enumerate(group, 1):
            fixed = 0
            for el in sl["elements"]:
                if not legal.match(el.get("name") or ""):
                    fixed += 1
                    el["original_name"] = el["name"]
                    el["name"] = f"#s{gi}-unnamed-{fixed}"
                if el["name"].startswith("#s-") and not el["name"].startswith("#s" + str(gi) + "-"):
                    el["name"] = el["name"].replace("#s-", f"#s{gi}-", 1)
            phys.append({
                "id": f"{gi}.{si - 1}",
                "role": "anchor" if si == 1 else "accumulate",
                "shows_page_number": bool(sl["shows_page_number"]),
                "motion_in": sl["motion_in"],
                "elements": sl["elements"],
            })
        pages.append({
            "id": pid,
            "claim": group[0].get("claim") or f"（第 {gi} 逻辑页，待补 claim）",
            "physical_slides": phys,
        })

    return {
        "schema_version": 1,
        "derived_from_deck": True,
        "note": "由 plan_from_deck.py 从成品反推，用于与 deck 对齐；正式流程应先写 plan 再建稿",
        "deck": deck.name,
        "title": title or deck.stem,
        "logical_pages": pages,
    }


def main(argv: list[str] | None = None) -> int:
    _force_utf8_stdout()
    ap = argparse.ArgumentParser(description="Derive plan.json from a deck.")
    ap.add_argument("deck")
    ap.add_argument("--out", required=True)
    ap.add_argument("--title", default="")
    args = ap.parse_args(argv)

    deck = Path(args.deck)
    if not deck.is_file():
        print(f"ERROR: {deck} not found", file=sys.stderr)
        return 2
    try:
        plan = build(deck, args.title)
    except (zipfile.BadZipFile, etree.XMLSyntaxError, KeyError) as exc:
        print(f"ERROR: cannot read {deck}: {exc}", file=sys.stderr)
        return 2

    Path(args.out).write_text(json.dumps(plan, ensure_ascii=False, indent=2),
                              encoding="utf-8")
    n_phys = sum(len(p["physical_slides"]) for p in plan["logical_pages"])
    print(f"wrote {args.out}: {len(plan['logical_pages'])} logical / {n_phys} physical pages")

    # Default PowerPoint names ("文本框 4") are a real debt: they cannot carry
    # Morph continuity and they make every later diff unreadable.
    import re as _re
    legal = _re.compile(r"^(?:!!k-|!!scene-|#s(?:\d+)?-|deco-)")
    unnamed = sorted({el["name"] for p in plan["logical_pages"]
                      for s in p["physical_slides"]
                      for el in s["elements"]
                      if not legal.match(el.get("name") or "")})
    if unnamed:
        print()
        print(f"注意：{len(unnamed)} 个形状是 PowerPoint 默认名（形如「文本框 4」）：")
        for n in unnamed[:8]:
            print(f"  - {n}")
        if len(unnamed) > 8:
            print(f"  … 另有 {len(unnamed) - 8} 个")
        print("这些名字不能承载 Morph 连续性，也会让后续差异检查不可读；"
              "按 02-naming-and-conventions.md 改名。")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
