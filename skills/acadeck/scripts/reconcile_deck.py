#!/usr/bin/env python
"""Reconcile a deck the *user* edited against the version we last produced.

Why this exists
---------------
The usual PPT skill regenerates the deck from markdown/HTML, so any edit a human
makes is lost on the next build and feedback can only come back as a new round
of chat. acadeck is native instead: the ``.pptx`` is the source of truth and we
only mutate it. That only works if we can *read* what the human changed.

This tool diffs two decks and reports, per slide and per shape:

* text changed
* geometry moved / resized
* shape added or deleted
* animation or transition changed
* slides added or removed

The output is meant to be handed back to the agent so it can update
``plan.json`` and continue from the human's version -- not regenerate.

Usage
-----
    python reconcile_deck.py before.pptx after.pptx
    python reconcile_deck.py before.pptx after.pptx --json diff.json --md diff.md
    python reconcile_deck.py before.pptx after.pptx --ignore-effects

Exit codes: 0 no differences, 1 differences found, 2 cannot read.
"""
from __future__ import annotations

import argparse
import json
import re
import sys
import zipfile
from dataclasses import dataclass, field
from pathlib import Path

from lxml import etree

P = "http://schemas.openxmlformats.org/presentationml/2006/main"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
EMU_PER_PT = 12700


def _force_utf8_stdout() -> None:
    for stream in (sys.stdout, sys.stderr):
        enc = (getattr(stream, "encoding", "") or "").lower().replace("-", "")
        if enc != "utf8":
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")  # type: ignore[union-attr]
            except (AttributeError, ValueError):
                pass


@dataclass
class Shape:
    name: str
    kind: str
    x: int = 0
    y: int = 0
    cx: int = 0
    cy: int = 0
    text: str = ""
    z: int = 0
    has_timing: bool = False


@dataclass
class Slide:
    index: int
    shapes: dict[str, Shape] = field(default_factory=dict)
    order: list[str] = field(default_factory=list)
    transition: str = ""
    anim_nodes: int = 0


def slide_parts(zf: zipfile.ZipFile) -> list[str]:
    """Slides in **presentation order**, not filename order.

    PowerPoint's "move slide" only rewrites ``p:sldIdLst``; the part filenames
    never change. Reading by filename therefore makes a moved page look like it
    stayed put while everything around it changed.
    """
    names = [n for n in zf.namelist() if re.fullmatch(r"ppt/slides/slide\d+\.xml", n)]
    fallback = sorted(names, key=lambda n: int(re.search(r"(\d+)", Path(n).stem).group(1)))  # type: ignore[union-attr]
    try:
        pres = etree.fromstring(zf.read("ppt/presentation.xml"))
        rels = etree.fromstring(zf.read("ppt/_rels/presentation.xml.rels"))
    except (KeyError, etree.XMLSyntaxError):
        return fallback

    target_by_id = {}
    for rel in rels.iter(f"{{{PKG_REL}}}Relationship"):
        target = (rel.get("Target") or "").lstrip("/")
        if not target.startswith("ppt/"):
            target = "ppt/" + target
        target_by_id[rel.get("Id")] = target

    ordered: list[str] = []
    lst = pres.find(f"{{{P}}}sldIdLst")
    if lst is not None:
        for sid in lst:
            rid = sid.get(f"{{{R}}}id")
            part = target_by_id.get(rid, "")
            if part in names:
                ordered.append(part)
    # Trust sldIdLst even when it is SHORTER than the number of slide parts:
    # a deleted slide can leave an orphan part behind, and falling back to
    # filename order would silently hide the deletion.
    return ordered if ordered else fallback


def shape_text(sp) -> str:
    return "".join(t.text or "" for t in sp.iter(f"{{{A}}}t")).strip()


def read_deck(path: Path) -> list[Slide]:
    with zipfile.ZipFile(path) as zf:
        parts = slide_parts(zf)
        slides: list[Slide] = []
        for i, part in enumerate(parts, 1):
            root = etree.fromstring(zf.read(part))
            slide = Slide(index=i)
            for z, sp in enumerate(root.iter(f"{{{P}}}sp", f"{{{P}}}pic",
                                             f"{{{P}}}graphicFrame", f"{{{P}}}cxnSp")):
                c_nv = sp.find(f".//{{{P}}}cNvPr")
                if c_nv is None:
                    continue
                name = c_nv.get("name") or f"<{etree.QName(sp).localname}#{c_nv.get('id')}>"
                xfrm = sp.find(f".//{{{A}}}xfrm")
                x = y = cx = cy = 0
                if xfrm is not None:
                    off = xfrm.find(f"{{{A}}}off")
                    ext = xfrm.find(f"{{{A}}}ext")
                    if off is not None:
                        x, y = int(off.get("x", 0)), int(off.get("y", 0))
                    if ext is not None:
                        cx, cy = int(ext.get("cx", 0)), int(ext.get("cy", 0))
                slide.shapes[name] = Shape(
                    name=name, kind=etree.QName(sp).localname,
                    x=x, y=y, cx=cx, cy=cy, text=shape_text(sp), z=z)
                slide.order.append(name)

            tr = root.find(f"{{{P}}}transition")
            if tr is not None:
                kids = [etree.QName(c).localname for c in tr
                        if etree.QName(c).localname not in ("sndAc", "extLst")]
                slide.transition = ",".join(kids)
            slide.anim_nodes = len(list(root.iter(f"{{{P}}}cTn")))
            slides.append(slide)
        return slides


def fingerprint(deck: list[Slide]) -> list[str]:
    """Per-slide semantic hash: names + kind + geometry + text + transition.

    Byte-level comparison is useless through COM: PowerPoint re-serialises
    ids/timestamps on every save, so two identical builds differ in most
    parts. This hash is the metric that *is* stable, and therefore the right
    one to judge "did this slide actually change?".
    """
    import hashlib
    out: list[str] = []
    for slide in deck:
        payload = json.dumps(
            [[n, sh.kind, sh.x, sh.y, sh.cx, sh.cy, sh.text]
             for n, sh in slide.shapes.items()]
            + [slide.transition, slide.anim_nodes],
            ensure_ascii=False, sort_keys=True)
        out.append(hashlib.sha256(payload.encode("utf-8")).hexdigest()[:10])
    return out


def pt(emu: int) -> float:
    return round(emu / EMU_PER_PT, 2)


def _text_of(slide: "Slide") -> str:
    return " ".join(sh.text for sh in slide.shapes.values() if sh.text)


def slide_similarity(a: "Slide", b: "Slide") -> float:
    """How likely are these two slides the same page after an edit?

    Shape names are the strong signal (they survive text edits); the text is a
    weaker one (it changes when the author rewrites the sentence). Reordering a
    deck keeps both, so a moved page still scores high.
    """
    import difflib
    na, nb = set(a.shapes), set(b.shapes)
    if not na and not nb:
        name_score = 1.0
    elif not na or not nb:
        name_score = 0.0
    else:
        name_score = len(na & nb) / len(na | nb)
    text_score = difflib.SequenceMatcher(None, _text_of(a), _text_of(b)).ratio()
    return round(0.65 * name_score + 0.35 * text_score, 4)


def match_slides(before: list["Slide"], after: list["Slide"],
                 threshold: float = 0.5) -> tuple[dict[int, int], list[int], list[int]]:
    """Greedy best-match pairing, so a **moved** page is not read as delete+add.

    Returns ``(after_index -> before_index, added_after, removed_before)`` with
    all indices 1-based.
    """
    pairs: list[tuple[float, int, int]] = []
    for ai, a in enumerate(after, 1):
        for bi, b in enumerate(before, 1):
            score = slide_similarity(a, b)
            if score >= threshold:
                pairs.append((score, ai, bi))
    pairs.sort(reverse=True)

    mapping: dict[int, int] = {}
    used_before: set[int] = set()
    for score, ai, bi in pairs:
        if ai in mapping or bi in used_before:
            continue
        mapping[ai] = bi
        used_before.add(bi)

    added = [i for i in range(1, len(after) + 1) if i not in mapping]
    removed = [i for i in range(1, len(before) + 1) if i not in used_before]
    return mapping, added, removed


def diff_slides(before: list[Slide], after: list[Slide],
                min_move_pt: float = 0.5,
                threshold: float = 0.5) -> dict:
    """Diff two decks **after pairing slides by similarity**, not by index.

    Pairing by index is wrong the moment the user reorders pages: it reports
    every subsequent page as changed. Pairing by similarity lets a moved page
    keep its identity, so the report says "page 7 moved to position 2".
    """
    mapping, added, removed = match_slides(before, after, threshold)
    report: dict = {
        "slides_added": added,
        "slides_removed": removed,
        "slides_moved": [],
        "slide_map": {str(a): b for a, b in sorted(mapping.items())},
        "slides": [],
    }

    for ai, bi in sorted(mapping.items()):
        if ai != bi:
            report["slides_moved"].append({
                "from": bi, "to": ai,
                "similarity": slide_similarity(after[ai - 1], before[bi - 1]),
            })

        b, a = before[bi - 1], after[ai - 1]
        changes: list[dict] = []
        names_b, names_a = set(b.shapes), set(a.shapes)

        for name in sorted(names_b - names_a):
            changes.append({"type": "shape_removed", "shape": name,
                            "detail": "在用户版本里已删除"})
        for name in sorted(names_a - names_b):
            sh = a.shapes[name]
            changes.append({"type": "shape_added", "shape": name,
                            "detail": f"用户新增（{sh.kind}）：{sh.text[:40]!r}"})

        for name in sorted(names_b & names_a):
            sb, sa = b.shapes[name], a.shapes[name]
            if sb.text != sa.text:
                changes.append({"type": "text_changed", "shape": name,
                                "before": sb.text[:120], "after": sa.text[:120]})
            dx, dy = pt(sa.x - sb.x), pt(sa.y - sb.y)
            dw, dh = pt(sa.cx - sb.cx), pt(sa.cy - sb.cy)
            if max(abs(dx), abs(dy), abs(dw), abs(dh)) >= min_move_pt:
                changes.append({"type": "geometry_changed", "shape": name,
                                "dx_pt": dx, "dy_pt": dy,
                                "dw_pt": dw, "dh_pt": dh,
                                "box_after": [pt(sa.x), pt(sa.y), pt(sa.cx), pt(sa.cy)]})

        if b.transition != a.transition:
            changes.append({"type": "transition_changed",
                            "before": b.transition or "none",
                            "after": a.transition or "none"})
        if b.anim_nodes != a.anim_nodes:
            changes.append({"type": "animation_changed",
                            "before_nodes": b.anim_nodes, "after_nodes": a.anim_nodes})

        if not (names_b - names_a) and not (names_a - names_b) and b.order != a.order:
            changes.append({"type": "z_order_changed",
                            "before": b.order[:8], "after": a.order[:8]})

        if changes or ai != bi:
            report["slides"].append({"slide": ai, "from_slide": bi, "changes": changes})

    report["summary"] = {
        "slides_before": len(before), "slides_after": len(after),
        "slides_changed": len([s for s in report["slides"] if s["changes"]]),
        "slides_moved": len(report["slides_moved"]),
        "slides_added": len(added), "slides_removed": len(removed),
        "total_changes": sum(len(s["changes"]) for s in report["slides"]),
    }
    return report


def slide_label(slide: "Slide", limit: int = 24) -> str:
    """A short human handle for a slide.

    Picking the *shortest* text gives junk like "2" or "12%" (page numbers, KPI
    fragments). Prefer the longest line that actually reads like language.
    """
    NL, CR = chr(10), chr(13)
    texts: list[str] = []
    for sh in slide.shapes.values():
        t = (sh.text or "").replace(NL, " ").replace(CR, " ").strip()
        if not t:
            continue
        cjk = sum(1 for ch in t if "\u4e00" <= ch <= "\u9fff")
        if cjk >= 2 or len(t) >= 6:
            texts.append(t)
    if not texts:
        return f"<{len(slide.shapes)} shapes>"
    best = max(texts, key=lambda t: (sum(1 for ch in t if "\u4e00" <= ch <= "\u9fff"), len(t)))
    return best[:limit]


def status_lines(report: dict, before: list["Slide"], after: list["Slide"]) -> list[str]:
    """A git-status style summary: one line per slide, code first.

    Codes follow git's vocabulary: ``R`` renamed (here: moved), ``M`` modified,
    ``A`` added, ``D`` deleted. Unlike git we also know *why* a pair matched, so
    the similarity is printed next to ``R``.
    """
    rows: list[tuple[str, str]] = []
    moved = {mv["to"]: mv for mv in report.get("slides_moved", [])}
    changed = {sl["slide"]: sl for sl in report["slides"]}

    for ai in range(1, len(after) + 1):
        if ai in moved:
            mv = moved[ai]
            extra = ""
            if ai in changed and changed[ai]["changes"]:
                extra = f"，另有 {len(changed[ai]['changes'])} 处修改"
            rows.append(("R", f"原第 {mv['from']} 页 → 现第 {ai} 页  "
                              f"「{slide_label(after[ai - 1])}」  "
                              f"相似度 {mv['similarity']:.2f}{extra}"))
        elif ai in changed and changed[ai]["changes"]:
            n = len(changed[ai]["changes"])
            rows.append(("M", f"第 {ai} 页  「{slide_label(after[ai - 1])}」  {n} 处修改"))
        elif ai in report["slides_added"]:
            rows.append(("A", f"现第 {ai} 页  「{slide_label(after[ai - 1])}」"))
        else:
            rows.append((" ", f"第 {ai} 页  「{slide_label(after[ai - 1])}」  未变"))

    for bi in report["slides_removed"]:
        rows.append(("D", f"原第 {bi} 页  「{slide_label(before[bi - 1])}」"))

    if not any(code.strip() for code, _ in rows):
        return ["（无变化）"]

    width = max(len(text) for _code, text in rows)
    out = []
    for code, text in rows:
        out.append(f"{code:>2}  {text}")
    return out


def to_markdown(report: dict, before: str, after: str,
                before_slides: list["Slide"] | None = None,
                after_slides: list["Slide"] | None = None) -> str:
    s = report["summary"]
    out = ["# 用户改动对账\n",
           f"- 基线：`{before}`",
           f"- 用户版：`{after}`",
           f"- 页数：{s['slides_before']} → {s['slides_after']}",
           f"- 改动：{s['total_changes']} 处，涉及 {s['slides_changed']} 页",
           f"- 移动：{s['slides_moved']} 页；新增 {s['slides_added']} 页；"
           f"删除 {s['slides_removed']} 页",
           ""]
    if before_slides is not None and after_slides is not None:
        out.append("```")
        out.extend(status_lines(report, before_slides, after_slides))
        out.append("```")
        out.append("")
    if report["slides_added"]:
        out.append(f"**新增幻灯片**（现第）：{report['slides_added']}\n")
    if report["slides_removed"]:
        out.append(f"**删除幻灯片**（原第）：{report['slides_removed']}\n")
    if report.get("slides_moved"):
        out.append("**页面被移动**（按相似度配对，不是删了重建）：\n")
        for mv in report["slides_moved"]:
            out.append(f"- 原第 {mv['from']} 页 → 现第 {mv['to']} 页"
                       f"（相似度 {mv['similarity']:.2f}）")
        out.append("")

    label = {"text_changed": "改字", "geometry_changed": "挪位/改尺寸",
             "shape_added": "加形状", "shape_removed": "删形状",
             "transition_changed": "改切换", "animation_changed": "改动画",
             "z_order_changed": "改层级"}

    for slide in report["slides"]:
        moved = slide.get("from_slide") not in (None, slide["slide"])
        suffix = f"（原第 {slide['from_slide']} 页）" if moved else ""
        out.append(f"## 第 {slide['slide']} 页{suffix}\n")
        if not slide["changes"]:
            out.append("- （仅位置变化，内容未改）\n")
            continue
        for c in slide["changes"]:
            tag = label.get(c["type"], c["type"])
            if c["type"] == "text_changed":
                out.append(f"- **{tag}** · `{c['shape']}`\n"
                           f"  - 原：{c['before']!r}\n  - 现：{c['after']!r}")
            elif c["type"] == "geometry_changed":
                out.append(f"- **{tag}** · `{c['shape']}` 位移 "
                           f"({c['dx_pt']:+.1f}, {c['dy_pt']:+.1f}) pt，"
                           f"尺寸 ({c['dw_pt']:+.1f}, {c['dh_pt']:+.1f}) pt")
            elif c["type"] in ("shape_added", "shape_removed"):
                out.append(f"- **{tag}** · `{c['shape']}`：{c['detail']}")
            elif c["type"] == "transition_changed":
                out.append(f"- **{tag}**：{c['before']} → {c['after']}")
            elif c["type"] == "animation_changed":
                out.append(f"- **{tag}**：{c['before_nodes']} → "
                           f"{c['after_nodes']} 个时间节点")
            elif c["type"] == "z_order_changed":
                out.append(f"- **{tag}**：{c['before']} → {c['after']}")
        out.append("")

    out.append("## 接下来怎么做\n")
    out.append("1. 把改动**写回 `plan.json`**（改字→text；挪位→bbox；加删形状→elements；移页→physical_slides 顺序）。")
    out.append("2. 不要重新生成整份 deck，也不要覆盖用户版本：把用户版另存为工作副本后增量修改。")
    out.append("3. 若改动触及页面结构，按 S4 重跑 `verify_plan.py` 并回 S6。")
    return "\n".join(out) + "\n"


def main(argv: list[str] | None = None) -> int:
    _force_utf8_stdout()
    ap = argparse.ArgumentParser(description="Diff a user-edited deck against ours.")
    ap.add_argument("before")
    ap.add_argument("after", nargs="?", help="omit with --fingerprint to hash one deck")
    ap.add_argument("--json", help="write machine-readable diff here")
    ap.add_argument("--md", help="write a human report here")
    ap.add_argument("--min-move-pt", type=float, default=0.5,
                    help="ignore geometry deltas smaller than this (default 0.5pt)")
    ap.add_argument("--quiet", action="store_true")
    ap.add_argument("--fingerprint", action="store_true",
                    help="print per-slide semantic hashes instead of a diff")
    args = ap.parse_args(argv)

    b_path = Path(args.before)
    a_path = Path(args.after) if args.after else None
    for p in [x for x in (b_path, a_path) if x is not None]:
        if not p.is_file():
            print(f"ERROR: {p} not found", file=sys.stderr)
            return 2

    try:
        before = read_deck(b_path)
        after = read_deck(a_path) if a_path else None
    except (zipfile.BadZipFile, etree.XMLSyntaxError) as exc:
        print(f"ERROR: cannot read deck: {exc}", file=sys.stderr)
        return 2

    if args.fingerprint:
        fb = fingerprint(before)
        if after is None:
            for i, h in enumerate(fb, 1):
                print(f"p{i}: {h}")
            return 0
        fa = fingerprint(after)
        same = 0
        for i in range(max(len(fb), len(fa))):
            hb = fb[i] if i < len(fb) else "-"
            ha = fa[i] if i < len(fa) else "-"
            mark = "SAME" if hb == ha else "DIFF"
            if hb == ha:
                same += 1
            print(f"p{i + 1}: {hb}  {ha}  {mark}")
        total = max(len(fb), len(fa))
        print(f"\n{same}/{total} slides semantically identical")
        return 0 if same == max(len(fb), len(fa)) else 1
        return 0 if same == max(len(fb), len(fa)) else 1

    report = diff_slides(before, after, args.min_move_pt)
    md = to_markdown(report, str(b_path), str(a_path), before, after)

    if not args.quiet:
        print(md)
    if args.json:
        Path(args.json).write_text(json.dumps(report, ensure_ascii=False, indent=2),
                                   encoding="utf-8")
        print(f"json: {args.json}")
    if args.md:
        Path(args.md).write_text(md, encoding="utf-8")
        print(f"md:   {args.md}")

    changed = (report["summary"]["total_changes"]
               or report["summary"]["slides_moved"]
               or report["summary"]["slides_added"]
               or report["summary"]["slides_removed"])
    return 1 if changed else 0


if __name__ == "__main__":
    raise SystemExit(main())
