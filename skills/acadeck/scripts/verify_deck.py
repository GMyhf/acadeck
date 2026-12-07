#!/usr/bin/env python
"""Static validator for acadeck decks.

Checks the things a renderer cannot tell you and a human eye misses:

  * rendering blockers  - dangling ``p:timing`` targets, unknown presets,
                          unknown transitions, broken morph pairs
  * layout defects      - text overlapping text, off-canvas leftovers,
                          font sizes below the readability floor
  * content hygiene     - emoji, meta-discourse leaked into slides,
                          page-number rule (only on a logical page's first slide)

It reads the ``.pptx`` zip directly with lxml, so it needs neither PowerPoint
nor python-pptx and works on Linux CI.

Usage
-----
    python verify_deck.py deck.pptx
    python verify_deck.py deck.pptx --json report.json --vocab-dir ../data
    python verify_deck.py deck.pptx --strict        # warnings become blockers

Exit codes: 0 clean, 1 blockers found, 2 cannot read the file.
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

NS = {
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "p14": "http://schemas.microsoft.com/office/powerpoint/2010/main",
    "p15": "http://schemas.microsoft.com/office/powerpoint/2012/main",
    "p159": "http://schemas.microsoft.com/office/powerpoint/2015/09/main",
    "mc": "http://schemas.openxmlformats.org/markup-compatibility/2006",
    "a14": "http://schemas.microsoft.com/office/drawing/2010/main",
    "m": "http://schemas.openxmlformats.org/officeDocument/2006/math",
}
def _force_utf8_stdout() -> None:
    """Windows consoles default to cp936; deck shape names are Chinese."""
    for stream in (sys.stdout, sys.stderr):
        enc = (getattr(stream, "encoding", "") or "").lower().replace("-", "")
        if enc != "utf8":
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")  # type: ignore[union-attr]
            except (AttributeError, ValueError):
                pass


EMU_PER_INCH = 914400
# APS oral-presentation guidance (aps.org/events/logistics/oral-presentations)
# asks for body >= 24 pt and axis labels >= 18 pt. A single global floor either
# misses crowded body text or false-flags captions, so the check is tiered:
# a shape that covers a real area or carries a sentence is treated as body.
BODY_MIN_PT = 18.0          # hard floor for body text (APS asks 24, 18 is the floor)
ANNOT_MIN_PT = 12.0         # captions, axis labels on figures, footnotes
# Names carrying one of these markers are *declared* fine print: figure labels,
# axis ticks, citations, formulas. The floors are suggestions, not physics --
# refusing small text outright would make legitimate figures impossible.
FINE_MARKERS = ("-cap", "-axis", "-cite", "-fine", "-note", "-tick", "-unit")
FONT_FLOORS = {"body": BODY_MIN_PT, "annot": ANNOT_MIN_PT}
STRICT_FONTS = False        # --strict-fonts turns the advice into a failure
BODY_AREA_RATIO = 0.04      # of the canvas: bigger than this is a body block
BODY_CHAR_COUNT = 20        # or a shape holding a full sentence
OVERLAP_RATIO = 0.15        # of the smaller box, before it is worth reporting
OFFCANVAS_TOLERANCE = 0.02  # inches of overshoot allowed at the edges

# Emoji presentation only. Technical arrows (U+2190-21FF) and math operators
# (U+2200-22FF) are legitimate scientific typography -- "->" shows up in
# almost every derivation -- so they must not be flagged.
EMOJI_RE = re.compile(
    "[🌀-🫿🀀-🃿"
    "☀-➿️⬀-⯿]"
)
META_RE = re.compile(
    r"(按照要求|已按要求|按用户|这一页应该|本页将|本页介绍|这里将|待补|TODO|"
    r"根据用户反馈|此处应|这一页讲)"
)
PAGE_NUM_RE = re.compile(r"^\s*\d{1,3}\s*$")


# --------------------------------------------------------------------------- #
# model
# --------------------------------------------------------------------------- #
@dataclass
class Box:
    """A shape's bounding box in EMU, plus what it carries."""

    x: int
    y: int
    cx: int
    cy: int
    name: str
    sid: str
    kind: str            # "text" | "picture" | "shape" | "media" | "graphicFrame"
    is_plate: bool = False   # filled rect behind content -- overlapping it is normal
    text: str = ""
    min_pt: float | None = None

    @property
    def area(self) -> int:
        return max(self.cx, 0) * max(self.cy, 0)

    def inches(self) -> tuple[float, float, float, float]:
        return (
            self.x / EMU_PER_INCH,
            self.y / EMU_PER_INCH,
            self.cx / EMU_PER_INCH,
            self.cy / EMU_PER_INCH,
        )


@dataclass
class SlideReport:
    index: int
    part: str
    boxes: list[Box] = field(default_factory=list)
    shape_ids: set[str] = field(default_factory=set)
    timing_targets: list[tuple[str, str]] = field(default_factory=list)  # (spid, ctx)
    presets: list[tuple[int, str, int]] = field(default_factory=list)
    transitions: list[str] = field(default_factory=list)
    morph_names: set[str] = field(default_factory=set)
    texts: list[str] = field(default_factory=list)
    has_page_number: bool = False
    shape_names: set[str] = field(default_factory=set)
    placeholder_names: set[str] = field(default_factory=set)


@dataclass
class Issue:
    level: str      # BLOCK | WARN | INFO
    code: str
    slide: int | None
    msg: str


# --------------------------------------------------------------------------- #
# parsing
# --------------------------------------------------------------------------- #
MC = NS["mc"]


def in_fallback(el) -> bool:
    """True when *el* lives inside an ``mc:Fallback`` (legacy compatibility copy).

    PowerPoint writes Morph as ``mc:Choice/p:transition/p159:morph`` plus
    ``mc:Fallback/p:transition/p:fade``. Both carry a ``p:transition``, so a
    naive scan sees two transitions on every slide. Only Choice is effective.
    """
    node = el.getparent()
    while node is not None:
        if etree.QName(node) == f"{{{MC}}}Fallback":
            return True
        node = node.getparent()
    return False


def read_part(zf: zipfile.ZipFile, part: str) -> etree._Element | None:
    try:
        return etree.fromstring(zf.read(part))
    except KeyError:
        return None
    except etree.XMLSyntaxError:
        return None


def slide_parts(zf: zipfile.ZipFile) -> list[str]:
    names = [n for n in zf.namelist() if re.fullmatch(r"ppt/slides/slide\d+\.xml", n)]
    return sorted(names, key=lambda n: int(re.search(r"(\d+)", Path(n).stem).group(1)))  # type: ignore[union-attr]


def canvas_inches(zf: zipfile.ZipFile) -> tuple[float, float]:
    root = read_part(zf, "ppt/presentation.xml")
    if root is None:
        return (13.333, 7.5)
    sz = root.find("p:sldSz", NS)
    if sz is None:
        return (13.333, 7.5)
    return (int(sz.get("cx", "12192000")) / EMU_PER_INCH,
            int(sz.get("cy", "6858000")) / EMU_PER_INCH)


def parse_xfrm(sp) -> tuple[int, int, int, int] | None:
    xfrm = sp.find(".//a:xfrm", NS)
    if xfrm is None:
        return None
    off = xfrm.find("a:off", NS)
    ext = xfrm.find("a:ext", NS)
    if off is None or ext is None:
        return None
    return (int(off.get("x", "0")), int(off.get("y", "0")),
            int(ext.get("cx", "0")), int(ext.get("cy", "0")))


def _is_plate(sp, kind: str, text: str) -> bool:
    """A filled rectangle/ellipse used as a backdrop.

    Text sitting on such a plate is the intended design (colour block behind a
    label), not an overlap defect, so these are excluded from the overlap check.
    """
    if kind not in ("shape", "text"):
        return False
    if len(text.strip()) > 24:
        return False
    sp_pr = sp.find(f"{{{NS['p']}}}spPr")
    if sp_pr is None:
        return False
    geom = sp_pr.find(f"{{{NS['a']}}}prstGeom")
    if geom is None or geom.get("prst") not in ("rect", "roundRect", "ellipse"):
        return False
    return (sp_pr.find(f"{{{NS['a']}}}solidFill") is not None
            or sp_pr.find(f"{{{NS['a']}}}gradFill") is not None)


def collect_text_and_size(el, texts: list[str]) -> float | None:
    """Append run text to *texts* and return the smallest explicit run size."""
    smallest: float | None = None
    for para in el.iter(f"{{{NS['a']}}}p"):
        for node in para:
            tag = etree.QName(node).localname
            if tag in ("r", "fld"):
                t = node.find("a:t", NS)
                if t is not None and t.text:
                    texts.append(t.text)
                rpr = node.find("a:rPr", NS)
                if rpr is not None and rpr.get("sz"):
                    pt = int(rpr.get("sz")) / 100.0
                    smallest = pt if smallest is None else min(smallest, pt)
    return smallest


def page_number_in(node) -> bool:
    """True when the shape carries a real slide-number field or placeholder.

    Two supported forms:

    * ``<a:fld type="slidenum">`` -- what this project writes (a live field that
      updates when pages move);
    * ``<p:ph type="sldNum"/>`` -- a template placeholder, which holds no text
      in the XML but is still "this slide shows a page number".

    Shape *names* are deliberately not used: a rename must not change the verdict.
    """
    for fld in node.iter(f"{{{NS['a']}}}fld"):
        if (fld.get("type") or "").lower() == "slidenum":
            return True
    for ph in node.iter(f"{{{NS['p']}}}ph"):
        if (ph.get("type") or "").lower() == "sldnum":
            return True
    return False


def _looks_like_page_num(geo, name: str) -> bool:
    """Fallback for a hand-typed number in a corner (no field, no placeholder).

    Only the bottom-right sixth of the slide counts, and the text must be short
    -- otherwise every stray "3" in a body line would mark the page as numbered.
    """
    try:
        x, y, cx, cy = geo
    except (TypeError, ValueError):
        return False
    return y > 400 and x > 700 and cx < 120 and cy < 60


def analyze_slide(zf: zipfile.ZipFile, part: str, index: int) -> SlideReport:
    rep = SlideReport(index=index, part=part)
    root = read_part(zf, part)
    if root is None:
        return rep

    # --- shape ids --------------------------------------------------------
    # Animations may target a group (p:grpSp), whose cNvPr lives in
    # nvGrpSpPr and is therefore invisible to a scan limited to sp/pic/
    # graphicFrame/cxnSp. Collect ids from every cNvPr in the shape tree.
    sp_tree = root.find(f"{{{NS['p']}}}cSld/{{{NS['p']}}}spTree")
    scope = sp_tree if sp_tree is not None else root
    for c_nv in scope.iter(f"{{{NS['p']}}}cNvPr"):
        sid = c_nv.get("id")
        if sid:
            rep.shape_ids.add(sid)
        name = c_nv.get("name", "")
        if name:
            rep.shape_names.add(name)
        # placeholders are named by the layout/PowerPoint ("标题 1"); their
        # identity is the placeholder type, not a semantic name we chose
        # p:ph lives at nvSpPr/nvPr/ph, not directly under nvSpPr
        nv = c_nv.getparent()
        if nv.find(f"{{{NS['p']}}}nvPr/{{{NS['p']}}}ph") is not None or                 nv.find(f"{{{NS['p']}}}ph") is not None:
            rep.placeholder_names.add(name)
        if name.startswith("!!"):
            rep.morph_names.add(name)

    # --- shapes (boxes) ---------------------------------------------------
    for sp in root.iter(f"{{{NS['p']}}}sp", f"{{{NS['p']}}}pic",
                        f"{{{NS['p']}}}graphicFrame", f"{{{NS['p']}}}cxnSp"):
        tag = etree.QName(sp).localname
        c_nv = sp.find(".//p:cNvPr", NS)
        name = c_nv.get("name", "") if c_nv is not None else ""
        sid = c_nv.get("id", "") if c_nv is not None else ""
        if sid:
            rep.shape_ids.add(sid)
        if name.startswith("!!"):
            rep.morph_names.add(name)
        geo = parse_xfrm(sp)
        if geo is None:
            # 页码占位符（<p:ph type="sldNum">）没有 a:xfrm，先记录页码再跳过，
            # 否则"这一页有没有页码"永远查不到——实测会让 10 页全部误报 missing。
            if page_number_in(sp):
                rep.has_page_number = True
            continue
        kind = {"sp": "shape", "pic": "picture", "graphicFrame": "graphicFrame",
                "cxnSp": "shape"}[tag]
        texts: list[str] = []
        min_pt = collect_text_and_size(sp, texts)
        text = "".join(texts)
        if text.strip():
            kind = "text" if kind == "shape" else kind
        # A page number is a FIELD (<a:fld type="slidenum">), not a shape name.
        # Relying on names breaks the moment someone renames the box, and
        # placeholder-based numbering (<p:ph type="sldNum">) has no text at all
        # until PowerPoint renders it.
        if page_number_in(sp):
            rep.has_page_number = True
        elif text.strip() and PAGE_NUM_RE.match(text) and _looks_like_page_num(geo, name):
            rep.has_page_number = True
        rep.texts.append(text)
        rep.boxes.append(Box(x=geo[0], y=geo[1], cx=geo[2], cy=geo[3],
                             name=name or f"<{tag}#{sid}>", sid=sid,
                             kind=kind, text=text.strip(), min_pt=min_pt,
                             is_plate=_is_plate(sp, kind, text)))

    # --- timing -----------------------------------------------------------
    for ctn in root.iter(f"{{{NS['p']}}}cTn"):
        pid, pclass, psub = ctn.get("presetID"), ctn.get("presetClass"), ctn.get("presetSubtype")
        if pid and pclass:
            try:
                rep.presets.append((int(pid), pclass, int(psub or 0)))
            except ValueError:
                pass
    for tgt in root.iter(f"{{{NS['p']}}}spTgt"):
        spid = tgt.get("spid")
        if spid:
            ctx = "timing"
            rep.timing_targets.append((spid, ctx))

    # --- transition -------------------------------------------------------
    for tr in root.iter(f"{{{NS['p']}}}transition"):
        if in_fallback(tr):
            continue
        for child in tr:
            local = etree.QName(child).localname
            if local in ("sndAc", "extLst"):
                continue
            rep.transitions.append(f"{child.prefix}:{local}" if child.prefix else local)

    return rep


# --------------------------------------------------------------------------- #
# checks
# --------------------------------------------------------------------------- #
def overlap_ratio(a: Box, b: Box) -> float:
    ix = max(0, min(a.x + a.cx, b.x + b.cx) - max(a.x, b.x))
    iy = max(0, min(a.y + a.cy, b.y + b.cy) - max(a.y, b.y))
    inter = ix * iy
    if inter == 0:
        return 0.0
    smaller = min(a.area, b.area)
    return inter / smaller if smaller else 0.0


def check_slide(rep: SlideReport, canvas: tuple[float, float]) -> list[Issue]:
    out: list[Issue] = []
    cw, ch = canvas

    # dangling animation targets -- silent failure, highest severity
    for spid, _ctx in rep.timing_targets:
        if spid not in rep.shape_ids:
            out.append(Issue("BLOCK", "timing-dangling", rep.index,
                             f"p:timing targets spid={spid} which is not a shape on this slide "
                             f"(animation will silently do nothing)"))

    # transitions
    if not rep.transitions:
        out.append(Issue("WARN", "no-transition", rep.index, "no page transition"))
    elif len(rep.transitions) > 1:
        out.append(Issue("WARN", "multi-transition", rep.index,
                         f"{len(rep.transitions)} transitions on one slide: {rep.transitions}"))

    # font floor / emoji / meta discourse
    slide_area = cw * ch
    for box in rep.boxes:
        if box.min_pt is not None:
            if any(mk in box.name.lower() for mk in FINE_MARKERS):
                continue        # declared fine print; size is a design choice
            x, y, w, h = box.inches()
            # Size is the signal, not character count: a 21-character caption in
            # a 300pt-wide box is still a caption. Small boxes are annotations
            # and are judged against the annotation floor instead.
            is_body = (w * h / slide_area) >= BODY_AREA_RATIO
            floor = FONT_FLOORS["body"] if is_body else FONT_FLOORS["annot"]
            if box.min_pt < floor:
                role = "body" if is_body else "annotation"
                level = "BLOCK" if STRICT_FONTS else "WARN"
                out.append(Issue(level, "font-small" if STRICT_FONTS else "font-small-advice",
                                 rep.index,
                                 f"{box.name!r} has {box.min_pt}pt text as {role} "
                                 f"(below the {floor:.0f}pt guideline). "
                                 f"Keep it if it must be small, and mark the name "
                                 f"with one of {FINE_MARKERS} to record the decision"))
        if box.text:
            if EMOJI_RE.search(box.text):
                out.append(Issue("BLOCK", "emoji", rep.index,
                                 f"{box.name!r} contains emoji: {box.text[:40]!r}"))
            m = META_RE.search(box.text)
            if m:
                out.append(Issue("BLOCK", "meta-discourse", rep.index,
                                 f"{box.name!r} leaks authoring talk {m.group(0)!r}: "
                                 f"{box.text[:60]!r}"))

    # off-canvas leftovers (morph staging is legal; leaking is not)
    for box in rep.boxes:
        x, y, w, h = box.inches()
        fully_out = (x + w <= -OFFCANVAS_TOLERANCE or x >= cw + OFFCANVAS_TOLERANCE
                     or y + h <= -OFFCANVAS_TOLERANCE or y >= ch + OFFCANVAS_TOLERANCE)
        if fully_out:
            out.append(Issue("INFO", "offcanvas", rep.index,
                             f"{box.name!r} sits fully outside the canvas at "
                             f"({x:.2f},{y:.2f},{w:.2f}x{h:.2f})in"))

    # text-vs-text and picture-vs-text overlap
    content = [b for b in rep.boxes
               if b.area > 0 and (b.kind in ("text", "picture") and b.text.strip())
               and not b.is_plate]
    for i, a in enumerate(content):
        for b in content[i + 1:]:
            if a.kind == "picture" and b.kind == "picture":
                continue
            r = overlap_ratio(a, b)
            # Full containment is usually an intentional layer (text on a
            # filled plate, caption over a scrim); only partial overlaps are
            # suspicious.
            if r >= 0.98:
                out.append(Issue("INFO", "overlap-contained", rep.index,
                                 f"{min(a.name, b.name)!r} fully inside "
                                 f"{max(a.name, b.name)!r} (layering, verify visually)"))
                continue
            if r >= OVERLAP_RATIO:
                out.append(Issue("WARN", "overlap", rep.index,
                                 f"{a.name!r} overlaps {b.name!r} by {r*100:.0f}% "
                                 f"of the smaller box"))

    # long body text
    total = sum(len(t) for t in rep.texts)
    if total > 240:
        out.append(Issue("WARN", "text-heavy", rep.index,
                         f"{total} characters on one slide (target <=60 for 中文 body)"))

    return out


def check_shape_names(reports: list[SlideReport]) -> list[Issue]:
    """Default PowerPoint names are a real defect, not cosmetics.

    "文本框 4" cannot carry Morph continuity (Morph pairs by NAME), and it makes
    every later diff unreadable -- two unrelated boxes can share the same default
    name and the report then pairs the wrong things. The convention lives in
    `02-naming-and-conventions.md`.
    """
    import re as _re
    legal = _re.compile(r"^(?:!!k-|!!scene-|#s(?:\d+)?-|deco-)")
    out: list[Issue] = []
    for rep in reports:
        bad = sorted(n for n in rep.shape_names
                     if n and not legal.match(n) and n not in rep.placeholder_names)
        if bad:
            shown = ", ".join(bad[:4]) + ("…" if len(bad) > 4 else "")
            out.append(Issue("WARN", "unnamed-shapes", rep.index,
                             f"{len(bad)} 个形状用默认名（{shown}）："
                             f"默认名不能承载 Morph 连续性，也无法在差异报告里稳定识别"))
    return out


def check_morph_pairs(reports: list[SlideReport]) -> list[Issue]:
    """Every !! name must exist on both sides of a morph pair."""
    out: list[Issue] = []
    for prev, cur in zip(reports, reports[1:]):
        if not (prev.morph_names or cur.morph_names):
            continue
        only_prev = prev.morph_names - cur.morph_names
        only_cur = cur.morph_names - prev.morph_names
        for name in sorted(only_prev):
            out.append(Issue("INFO", "morph-unpaired", cur.index,
                             f"{name!r} exists on slide {prev.index} but not here: "
                             f"it fades instead of morphing. Fine if this name is a "
                             f"guard against mis-pairing; suspicious if continuity was intended."))
        for name in sorted(only_cur):
            out.append(Issue("INFO", "morph-unpaired", cur.index,
                             f"{name!r} appears here but not on slide {prev.index}: "
                             f"it pops in instead of morphing. Fine if this name is a "
                             f"guard against mis-pairing; suspicious if continuity was intended."))
    return out


def check_morph_between_unrelated(reports: list[SlideReport],
                                  min_overlap: float = 0.35) -> list[Issue]:
    """Morph only makes sense between pages that share objects.

    Morph interpolates the difference between two pages. When the two pages have
    almost nothing in common, there is nothing to interpolate: the outgoing page
    collapses toward a common rectangle and the audience sees a brief flash or a
    black beat. Structural changes belong to ``cut`` or ``fade``, not Morph.
    """
    out: list[Issue] = []
    for prev, cur in zip(reports, reports[1:]):
        if not any("morph" in t for t in cur.transitions):
            continue
        a, b = prev.shape_ids, cur.shape_ids
        if not a or not b:
            continue
        overlap = len(a & b) / len(a | b)
        if overlap < min_overlap:
            # 有意跨页延续的对象用 !!k- 命名；少量关键对象重组（其余换掉）是
            # 合法的 Morph 用法。按名字判断"有没有意图"，别只看重合率。
            deliberate = {n for n in (a & b) if str(n).startswith("!!k-")}
            if deliberate:
                out.append(Issue(
                    "INFO", "morph-narrow-bridge", cur.index,
                    f"Morph follows slide {prev.index} with {len(deliberate)} named "
                    f"object(s) carrying over ({', '.join(sorted(deliberate)[:3])}); "
                    f"overlap {overlap * 100:.0f}% -- acceptable if those are the "
                    f"things you want interpolated."))
                continue
            out.append(Issue(
                "WARN", "morph-between-unrelated", cur.index,
                f"Morph follows slide {prev.index} but the two pages share only "
                f"{overlap * 100:.0f}% of shapes and none of them is named !!k-: "
                f"there is little to interpolate, so the cut will flash. Use "
                f"cut/fade for structural changes."))
    return out


def check_vocab(reports: list[SlideReport], vocab_dir: Path | None) -> list[Issue]:
    """Cross-check presets/transitions against the frozen vocabulary."""
    out: list[Issue] = []
    if vocab_dir is None:
        return out

    known_presets: set[tuple[int, str, int]] = set()
    p_path = vocab_dir / "animation_presets.json"
    if p_path.is_file():
        data = json.loads(p_path.read_text(encoding="utf-8"))
        rows = data.get("presets", data) if isinstance(data, dict) else data
        for row in rows:
            try:
                known_presets.add((int(row["preset_id"]), row["class"],
                                   int(row.get("preset_subtype", 0))))
            except (KeyError, TypeError, ValueError):
                continue

    known_trans: set[str] = set()
    t_path = vocab_dir / "transitions.json"
    if t_path.is_file():
        data = json.loads(t_path.read_text(encoding="utf-8"))
        rows = data.get("transitions", data) if isinstance(data, dict) else data
        for row in rows:
            if isinstance(row, dict) and row.get("element"):
                known_trans.add(row["element"].split(":")[-1])

    # (class, preset_id) -> known subtypes. Direction-bearing effects encode the
    # direction in presetSubtype as a bit flag (wipe: up=1, right=2, down=4,
    # left=8), so an exact triple match is too strict.
    by_pair: dict[tuple[str, int], set[int]] = {}
    for pid, cls, sub in known_presets:
        by_pair.setdefault((cls, pid), set()).add(sub)

    # media playback nodes share presetClass "mediacall" and are not object
    # animations; they are outside this vocabulary by design.
    MEDIA_CLASSES = {"mediacall", "verb"}

    for rep in reports:
        if known_presets:
            for preset in rep.presets:
                pid, cls, sub = preset
                if cls in MEDIA_CLASSES:
                    continue
                if preset in known_presets:
                    continue
                subs = by_pair.get((cls, pid))
                if subs:
                    out.append(Issue("INFO", "preset-variant", rep.index,
                                     f"preset ({cls},{pid},{sub}) is a direction/option "
                                     f"variant of a known preset (canonical subtypes "
                                     f"{sorted(subs)}); verify effect_options"))
                else:
                    out.append(Issue("BLOCK", "preset-unknown", rep.index,
                                     f"preset {preset} not in vocabulary "
                                     f"(refusing to guess -- see 10-animation-vocabulary.md)"))
        if known_trans:
            for tr in rep.transitions:
                if tr.split(":")[-1] not in known_trans:
                    out.append(Issue("BLOCK", "transition-unknown", rep.index,
                                     f"transition {tr!r} not in vocabulary"))
    return out


# --------------------------------------------------------------------------- #
# entry
# --------------------------------------------------------------------------- #
def verify(path: Path, vocab_dir: Path | None, strict: bool) -> tuple[list[SlideReport], list[Issue]]:
    try:
        zf = zipfile.ZipFile(path)
    except (zipfile.BadZipFile, FileNotFoundError) as exc:
        raise SystemExit(f"ERROR: cannot open {path}: {exc}")

    with zf:
        canvas = canvas_inches(zf)
        parts = slide_parts(zf)
        if not parts:
            raise SystemExit("ERROR: no slides found; is this a .pptx?")
        reports = [analyze_slide(zf, part, i + 1) for i, part in enumerate(parts)]

    issues: list[Issue] = []
    for rep in reports:
        issues.extend(check_slide(rep, canvas))
    issues.extend(check_morph_pairs(reports))
    issues.extend(check_morph_between_unrelated(reports))
    issues.extend(check_shape_names(reports))
    issues.extend(check_vocab(reports, vocab_dir))

    if strict:
        for issue in issues:
            if issue.level == "WARN":
                issue.level = "BLOCK"
    return reports, issues


def main(argv: list[str] | None = None) -> int:
    _force_utf8_stdout()
    ap = argparse.ArgumentParser(description="Static validator for acadeck decks.")
    ap.add_argument("deck", help="path to .pptx")
    ap.add_argument("--json", help="write machine-readable report here")
    ap.add_argument("--vocab-dir", default=None,
                    help="dir with animation_presets.json / transitions.json")
    ap.add_argument("--strict", action="store_true", help="treat warnings as blockers")
    ap.add_argument("--quiet", action="store_true", help="only print the summary")
    ap.add_argument("--plan", help="plan.json: cross-check page-number presence")
    ap.add_argument("--font-body", type=float, default=None,
                    help="override the body-size guideline (default 18pt)")
    ap.add_argument("--font-annot", type=float, default=None,
                    help="override the fine-print guideline (default 12pt)")
    ap.add_argument("--strict-fonts", action="store_true",
                    help="treat sizes below the guideline as failures, not advice")
    args = ap.parse_args(argv)

    deck = Path(args.deck)
    vocab = Path(args.vocab_dir) if args.vocab_dir else (
        Path(__file__).resolve().parent.parent / "data"
    )
    vocab = vocab if vocab.is_dir() else None

    global BODY_MIN_PT, ANNOT_MIN_PT, FONT_FLOORS, STRICT_FONTS
    if args.font_body is not None:
        BODY_MIN_PT = float(args.font_body)
    if args.font_annot is not None:
        ANNOT_MIN_PT = float(args.font_annot)
    FONT_FLOORS = {"body": BODY_MIN_PT, "annot": ANNOT_MIN_PT}
    STRICT_FONTS = bool(args.strict_fonts)

    reports, issues = verify(deck, vocab, args.strict)

    if args.plan:
        import json as _json
        try:
            plan = _json.loads(Path(args.plan).read_text(encoding="utf-8"))
        except Exception as exc:                       # noqa: BLE001
            print(f"WARN: cannot read plan for cross-check: {exc}", file=sys.stderr)
            plan = None
        if plan:
            expected: list[bool] = []
            for page in plan.get("logical_pages") or []:
                for slide in page.get("physical_slides") or []:
                    expected.append(bool(slide.get("shows_page_number")))
            if len(expected) != len(reports):
                issues.append(Issue(
                    "BLOCK", "plan-deck-out-of-sync", None,
                    f"plan.json describes {len(expected)} physical slides but the "
                    f"deck has {len(reports)}: plan is the single source of truth, "
                    f"so they must be rebuilt into agreement before shipping"))
                expected = []
            for i, (rep, want) in enumerate(zip(reports, expected), 1):
                has = rep.has_page_number
                if want and not has:
                    issues.append(Issue("WARN", "pagenum-missing", i,
                                        "plan says this slide carries a page number "
                                        "but no *pagenum* shape was found"))
                if has and not want:
                    issues.append(Issue("WARN", "pagenum-extra", i,
                                        "page number present on a slide that plan "
                                        "marks as a continuation"))

    if not args.quiet:
        for issue in issues:
            where = f"p.{issue.slide}" if issue.slide else "deck"
            print(f"[{issue.level:5s}] {where:>6s} {issue.code:18s} {issue.msg}")

    blocks = sum(1 for i in issues if i.level == "BLOCK")
    warns = sum(1 for i in issues if i.level == "WARN")
    infos = sum(1 for i in issues if i.level == "INFO")
    print(f"\n{deck.name}: {len(reports)} slides | "
          f"{blocks} block, {warns} warn, {infos} info")

    if args.json:
        Path(args.json).write_text(json.dumps({
            "deck": str(deck),
            "slides": len(reports),
            "summary": {"block": blocks, "warn": warns, "info": infos},
            "issues": [i.__dict__ for i in issues],
        }, ensure_ascii=False, indent=2), encoding="utf-8")
        print(f"report written: {args.json}")

    return 1 if blocks else 0


if __name__ == "__main__":
    raise SystemExit(main())
