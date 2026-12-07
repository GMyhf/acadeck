#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
probe_deck.py -- statistical forensics for a .pptx design system.

Why: a design system is a set of *distributions*, not a list of pages.  This
script parses a .pptx (zip + lxml), resolves group transforms to absolute EMU
coordinates, and emits the numbers a generator needs in order to reproduce the
deck's look: canvas, grid edges, colour frequencies, type scale, media rules,
and the full morph/timing motion graph.

Usage
-----
    python probe_deck.py <file.pptx>                    # human summary
    python probe_deck.py <file.pptx> --json out.json    # full machine stats
    python probe_deck.py <file.pptx> --tokens tok.json  # curated token schema
    python probe_deck.py <file.pptx> --trace motion.md  # per-page motion trace
    python probe_deck.py <file.pptx> --quiet

All numbers are measured; nothing is estimated.  EMU = 914400 per inch,
12700 per point.

Known limitation: a placeholder that inherits *both* geometry and run size from
a layout gets its bbox from the layout (placeholder_bbox) but its font size falls
back to p:defaultTextStyle, because the layout -> master -> theme style chain is
not fully resolved.  Decks built out of explicit text boxes (like the reference
deck) are unaffected.

Author: deck-forensics (CUPT reference deck analysis).
"""
from __future__ import annotations

import argparse
import collections
import hashlib
import json
import math
import os
import re
import struct
import sys
import zipfile
from xml.etree import ElementTree as ET

try:                                    # lxml is preferred but optional
    from lxml import etree as LET
    HAVE_LXML = True
except Exception:                       # pragma: no cover
    HAVE_LXML = False

EMU_IN = 914400
EMU_PT = 12700

# Colour-context (clrMap + clrScheme) is filled in by analyse() before shapes
# are parsed, so presets/scheme colours can be resolved to concrete hex.
_CTX = {"clrMap": {}, "scheme": {}, "default_sz": 2400,
        "theme_latin": None, "theme_ea": None, "ph_bbox": {}}


def placeholder_bbox(el):
    """BBox inherited from the layout for a placeholder without p:xfrm."""
    nv = None
    for tag in ("p:nvSpPr", "p:nvPicPr", "p:nvGraphicFramePr"):
        nv = child(el, tag)
        if nv is not None:
            break
    if nv is None:
        return None
    nvpr = child(nv, "p:nvPr")
    ph = child(nvpr, "p:ph") if nvpr is not None else None
    if ph is None:
        return None
    idx = ph.get("idx", "0")
    typ = ph.get("type", "body")
    return _CTX["ph_bbox"].get(idx) or _CTX["ph_bbox"].get(typ)


def resolve_color(el):
    """Colour element -> dict(hex, scheme, alpha, kind).

    Handles srgbClr / schemeClr / sysClr / prstClr / scrgbClr / hslClr.
    schemeClr is mapped through p:clrMap then the theme clrScheme, then
    scheme->phClr fallbacks are left as None.
    """
    if el is None:
        return None
    kind = local(el.tag)
    out = {"kind": kind, "hex": None, "scheme": None,
           "alpha": read_alpha(el), "mods": {}}
    for m in el:
        mt = local(m.tag)
        if mt in ("alpha", "lumMod", "lumOff", "tint", "shade", "satMod", "hueOff"):
            if mt != "alpha":
                out["mods"][mt] = attr_int(m, "val", None)
    if kind == "srgbClr":
        out["hex"] = (el.get("val") or "").upper()
    elif kind == "schemeClr":
        name = el.get("val")
        out["scheme"] = name
        mapped = _CTX["clrMap"].get(name, name)
        v = _CTX["scheme"].get(mapped) or _CTX["scheme"].get(name)
        if isinstance(v, dict):
            v = v.get("hex")
        out["hex"] = (v or "").upper() or None
    elif kind == "sysClr":
        out["hex"] = (el.get("lastClr") or "").upper()
        out["scheme"] = "sys:" + (el.get("val") or "")
    elif kind == "prstClr":
        out["hex"] = None
        out["preset"] = el.get("val")
    elif kind == "scrgbClr":
        try:
            r = attr_int(el, "r", 0) / 100000.0
            g = attr_int(el, "g", 0) / 100000.0
            b = attr_int(el, "b", 0) / 100000.0
            out["hex"] = "%02X%02X%02X" % (round(r * 255), round(g * 255), round(b * 255))
        except Exception:
            pass
    return out

NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "p14": "http://schemas.microsoft.com/office/powerpoint/2010/main",
    "p159": "http://schemas.microsoft.com/office/powerpoint/2015/09/main",
    "mc": "http://schemas.openxmlformats.org/markup-compatibility/2006",
    "a14": "http://schemas.microsoft.com/office/drawing/2010/main",
    "a16": "http://schemas.microsoft.com/office/drawing/2014/main",
    "am3d": "http://schemas.microsoft.com/office/drawing/2017/model3d",
    "asvg": "http://schemas.microsoft.com/office/drawing/2016/SVG/main",
}
for _k, _v in NS.items():
    if _k not in ("mc",):
        ET.register_namespace(_k, _v)

REL_NS = "{http://schemas.openxmlformats.org/package/2006/relationships}"
PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"


# --------------------------------------------------------------------------- #
# small helpers
# --------------------------------------------------------------------------- #
def q(tag):
    """'p:sp' -> '{ns}sp'."""
    pfx, _, local = tag.partition(":")
    return "{%s}%s" % (NS[pfx], local)


def local(tag):
    return tag.rsplit("}", 1)[-1] if "}" in tag else tag


def ns_of(tag):
    return tag[1:].split("}", 1)[0] if tag.startswith("{") else ""


def emu2in(v):
    return v / EMU_IN if v is not None else None


def r2(v, n=4):
    return None if v is None else round(v, n)


def pct(x, total):
    return 0.0 if not total else 100.0 * x / total


def parse_xml(data):
    if HAVE_LXML:
        return LET.fromstring(data)
    return ET.fromstring(data)


def attr_int(el, name, default=None):
    if el is None:
        return default
    v = el.get(name)
    if v is None:
        return default
    try:
        return int(float(v))
    except ValueError:
        return default


def descendants(el, tag):
    if el is None:
        return []
    return el.findall(".//" + q(tag))


def child(el, tag):
    return None if el is None else el.find(q(tag))


# --------------------------------------------------------------------------- #
# package
# --------------------------------------------------------------------------- #
class Package:
    def __init__(self, path):
        self.path = path
        self.z = zipfile.ZipFile(path)
        self.names = set(self.z.namelist())
        self._xml_cache = {}
        self.ct = self._read("[Content_Types].xml")
        self.defaults = {}
        self.overrides = {}
        if self.ct is not None:
            for m in re.finditer(r'<Default\s+Extension="([^"]+)"\s+ContentType="([^"]+)"', self.ct):
                self.defaults[m.group(1).lower()] = m.group(2)
            for m in re.finditer(r'<Override\s+PartName="([^"]+)"\s+ContentType="([^"]+)"', self.ct):
                self.overrides[m.group(1)] = m.group(2)

    def _read(self, name):
        if name not in self.names:
            return None
        data = self.z.read(name)
        try:
            return data.decode("utf-8-sig")
        except UnicodeDecodeError:
            return data.decode("utf-8", "replace")

    def xml(self, name):
        if name in self._xml_cache:
            return self._xml_cache[name]
        if name not in self.names:
            return None
        try:
            root = parse_xml(self.z.read(name))
        except Exception:
            root = None
        self._xml_cache[name] = root
        return root

    def rels(self, part):
        """part -> {rId: (target_part, type, external)}"""
        d = os.path.dirname(part)
        base = os.path.basename(part)
        relname = "%s/_rels/%s.rels" % (d, base) if d else "_rels/%s.rels" % base
        root = self.xml(relname)
        out = {}
        if root is None:
            return out
        for rel in root:
            rid = rel.get("Id")
            tgt = rel.get("Target", "")
            typ = rel.get("Type", "")
            ext = rel.get("TargetMode") == "External"
            if not ext:
                tgt = self._resolve(d, tgt)
            out[rid] = (tgt, typ.rsplit("/", 1)[-1], ext)
        return out

    @staticmethod
    def _resolve(base_dir, target):
        if target.startswith("/"):
            return target.lstrip("/")
        parts = (base_dir + "/" + target).split("/") if base_dir else target.split("/")
        stack = []
        for p in parts:
            if p == "..":
                if stack:
                    stack.pop()
            elif p not in ("", "."):
                stack.append(p)
        return "/".join(stack)

    def content_type(self, part):
        if part in self.overrides:
            return self.overrides[part]
        ext = part.rsplit(".", 1)[-1].lower()
        return self.defaults.get(ext, "")

    def media_bytes(self, part):
        if part in self.names:
            return self.z.read(part)
        return None


# --------------------------------------------------------------------------- #
# geometry
# --------------------------------------------------------------------------- #
class Xfrm:
    __slots__ = ("x", "y", "cx", "cy", "rot", "flipH", "flipV", "chx", "chy",
                 "chcx", "chcy", "has_ch")

    def __init__(self):
        self.x = self.y = 0
        self.cx = self.cy = 0
        self.rot = 0
        self.flipH = self.flipV = False
        self.chx = self.chy = 0
        self.chcx = self.chcy = 0
        self.has_ch = False


def read_xfrm(spPr, holder=None):
    """Read a:xfrm from spPr (or p:xfrm from graphicFrame holder)."""
    x = None
    if spPr is not None:
        x = child(spPr, "a:xfrm")
    if x is None and holder is not None:
        x = child(holder, "p:xfrm")
    out = Xfrm()
    if x is None:
        return None
    off = child(x, "a:off")
    ext = child(x, "a:ext")
    if off is not None:
        out.x = attr_int(off, "x", 0)
        out.y = attr_int(off, "y", 0)
    if ext is not None:
        out.cx = attr_int(ext, "cx", 0)
        out.cy = attr_int(ext, "cy", 0)
    out.rot = attr_int(x, "rot", 0) or 0
    out.flipH = x.get("flipH") in ("1", "true")
    out.flipV = x.get("flipV") in ("1", "true")
    cho = child(x, "a:chOff")
    che = child(x, "a:chExt")
    if cho is not None and che is not None:
        out.has_ch = True
        out.chx = attr_int(cho, "x", 0)
        out.chy = attr_int(cho, "y", 0)
        out.chcx = attr_int(che, "cx", 0)
        out.chcy = attr_int(che, "cy", 0)
    return out


class GroupMap:
    """Maps child coordinate space of a grpSp to slide space."""

    def __init__(self, xfrm=None, parent=None):
        self.parent = parent
        if xfrm is None:
            self.sx = self.sy = 1.0
            self.tx = self.ty = 0.0
        else:
            self.sx = (xfrm.cx / xfrm.chcx) if xfrm.has_ch and xfrm.chcx else 1.0
            self.sy = (xfrm.cy / xfrm.chcy) if xfrm.has_ch and xfrm.chcy else 1.0
            self.tx = xfrm.x - (xfrm.chx * self.sx if xfrm.has_ch else 0)
            self.ty = xfrm.y - (xfrm.chy * self.sy if xfrm.has_ch else 0)

    def apply(self, x, y, cx, cy):
        x2 = self.tx + x * self.sx
        y2 = self.ty + y * self.sy
        if self.parent is not None:
            return self.parent.apply(x2, y2, cx * self.sx, cy * self.sy)
        return x2, y2, cx * self.sx, cy * self.sy


# --------------------------------------------------------------------------- #
# fill / line / effect
# --------------------------------------------------------------------------- #
def read_alpha(color_el):
    if color_el is None:
        return None
    a = child(color_el, "a:alpha")
    if a is not None:
        return attr_int(a, "val", 100000)
    return None


def read_fill(spPr):
    """-> dict(kind=solid|grad|blip|none|patt, hex, alpha, stops, ang)"""
    if spPr is None:
        return {"kind": "inherit"}
    for tag in ("a:solidFill", "a:gradFill", "a:blipFill", "a:pattFill", "a:noFill"):
        el = child(spPr, tag)
        if el is None:
            continue
        kind = tag.split(":")[1][:-4]
        if kind == "none":
            return {"kind": "none"}
        if kind == "solid":
            clr = None
            for c in el:
                if local(c.tag).endswith("Clr"):
                    clr = c
                    break
            rc = resolve_color(clr) or {}
            return {"kind": "solid", "hex": rc.get("hex"), "alpha": rc.get("alpha"),
                    "scheme": rc.get("scheme"), "raw_kind": rc.get("kind")}
        if kind == "grad":
            gs = []
            gsl = child(el, "a:gsLst")
            if gsl is not None:
                for g in gsl.findall(q("a:gs")):
                    clr = None
                    for c in g:
                        if local(c.tag).endswith("Clr"):
                            clr = c
                    rc = resolve_color(clr) or {}
                    gs.append({"pos": attr_int(g, "pos", 0),
                               "hex": rc.get("hex"), "alpha": rc.get("alpha"),
                               "scheme": rc.get("scheme")})
            lin = child(el, "a:lin")
            path = child(el, "a:path")
            return {"kind": "grad", "stops": gs,
                    "ang": attr_int(lin, "ang", 0) if lin is not None else None,
                    "scaled": (lin.get("scaled") if lin is not None else None),
                    "path": (path.get("path") if path is not None else None)}
        if kind == "blip":
            return {"kind": "blip"}
        return {"kind": kind}
    return {"kind": "inherit"}


def read_line(spPr):
    ln = child(spPr, "a:ln") if spPr is not None else None
    if ln is None:
        return {"w": None, "kind": "inherit", "hex": None, "alpha": None, "dash": None}
    out = {"w": attr_int(ln, "w", None), "dash": None, "kind": "none",
           "hex": None, "alpha": None, "cap": ln.get("cap"), "scheme": None,
           "w_pt": (attr_int(ln, "w", None) / EMU_PT) if attr_int(ln, "w", None) else None}
    d = child(ln, "a:prstDash")
    if d is not None:
        out["dash"] = d.get("val")
    for tag in ("a:solidFill", "a:gradFill", "a:noFill"):
        el = child(ln, tag)
        if el is None:
            continue
        if tag == "a:noFill":
            out["kind"] = "none"
        elif tag == "a:solidFill":
            clr = None
            for c in el:
                if local(c.tag).endswith("Clr"):
                    clr = c
                    break
            out["kind"] = "solid"
            rc = resolve_color(clr) or {}
            out["hex"] = rc.get("hex")
            out["alpha"] = rc.get("alpha")
            out["scheme"] = rc.get("scheme")
        else:
            out["kind"] = "grad"
        break
    return out


def read_effects(spPr):
    eff = child(spPr, "a:effectLst") if spPr is not None else None
    if eff is None:
        return []
    out = []
    for el in eff:
        t = local(el.tag)
        if t == "outerShdw":
            clr = None
            for c in el:
                if local(c.tag).endswith("Clr"):
                    clr = c
            rc = resolve_color(clr) or {}
            out.append({"type": t, "blurRad": attr_int(el, "blurRad", 0),
                        "dist": attr_int(el, "dist", 0),
                        "dir": attr_int(el, "dir", 0),
                        "algn": el.get("algn"), "hex": rc.get("hex"),
                        "alpha": rc.get("alpha")})
        elif t in ("softEdge", "glow", "reflection", "innerShdw"):
            out.append({"type": t, "radius": attr_int(el, "rad", None)})
    return out


# --------------------------------------------------------------------------- #
# text
# --------------------------------------------------------------------------- #
def read_color_of_rpr(rpr):
    if rpr is None:
        return None, None, None
    sf = child(rpr, "a:solidFill")
    if sf is None:
        return None, None, None
    clr = None
    for c in sf:
        if local(c.tag).endswith("Clr"):
            clr = c
            break
    if clr is None:
        return None, None, None
    rc = resolve_color(clr) or {}
    return rc.get("hex"), rc.get("alpha"), rc.get("scheme") or rc.get("kind")


def read_run_props(rpr):
    if rpr is None:
        return {}
    hx, alpha, ckind = read_color_of_rpr(rpr)
    font = {}
    for k in ("latin", "ea", "cs", "sym"):
        el = child(rpr, "a:" + k)
        if el is not None:
            font[k] = el.get("typeface")
    return {
        "sz": attr_int(rpr, "sz", None),
        "b": rpr.get("b"),
        "i": rpr.get("i"),
        "u": rpr.get("u"),
        "spc": attr_int(rpr, "spc", None),
        "baseline": attr_int(rpr, "baseline", None),
        "lang": rpr.get("lang"),
        "color": hx,
        "color_alpha": alpha,
        "color_kind": ckind,
        "font": font,
        "hl": (child(rpr, "a:highlight") is not None),
    }


def read_para(ppr):
    if ppr is None:
        return {}
    ln = child(ppr, "a:lnSpc")
    sb = child(ppr, "a:spcBef")
    sa = child(ppr, "a:spcAft")
    out = {
        "algn": ppr.get("algn"),
        "marL": attr_int(ppr, "marL", None),
        "indent": attr_int(ppr, "indent", None),
        "lvl": attr_int(ppr, "lvl", None),
        "buNone": (child(ppr, "a:buNone") is not None),
        "lnSpc": None, "lnSpcKind": None,
        "spcBef": None, "spcAft": None,
        "tabLst": len(ppr.findall(".//" + q("a:tab"))),
        "defSz": None,
    }
    dr = child(ppr, "a:defRPr")
    if dr is not None and dr.get("sz"):
        out["defSz"] = attr_int(dr, "sz", None)
    if ln is not None:
        p = child(ln, "a:spcPct")
        pp = child(ln, "a:spcPts")
        if p is not None:
            out["lnSpc"] = attr_int(p, "val", None)
            out["lnSpcKind"] = "pct"
        elif pp is not None:
            out["lnSpc"] = attr_int(pp, "val", None)
            out["lnSpcKind"] = "pts"
    if sb is not None:
        pp = child(sb, "a:spcPts")
        out["spcBef"] = attr_int(pp, "val", None) if pp is not None else None
    if sa is not None:
        pp = child(sa, "a:spcPts")
        out["spcAft"] = attr_int(pp, "val", None) if pp is not None else None
    return out


def read_text(txBody, inherited_sz=None):
    """-> {paras:[{text, runs:[...], para:{...}}], chars, ...}"""
    res = {"paras": [], "chars": 0, "runs": 0, "sizes": [], "fonts": [],
           "colors": [], "algns": [], "lnspc": [], "spc": [], "bolds": 0}
    if txBody is None:
        return res
    body = child(txBody, "a:bodyPr")
    if body is not None:
        res["bodyPr"] = {
            "anchor": body.get("anchor"), "anchorCtr": body.get("anchorCtr"),
            "lIns": attr_int(body, "lIns", None), "tIns": attr_int(body, "tIns", None),
            "rIns": attr_int(body, "rIns", None), "bIns": attr_int(body, "bIns", None),
            "wrap": body.get("wrap"), "vert": body.get("vert"),
            "autofit": [local(c.tag) for c in body if local(c.tag).endswith("Fit") or local(c.tag) == "noAutofit"],
        }
    for p in txBody.findall(q("a:p")):
        ppr = child(p, "a:pPr")
        info = read_para(ppr)
        if info.get("algn"):
            res["algns"].append(info["algn"])
        if info.get("lnSpc") is not None and info.get("lnSpcKind") == "pct":
            res["lnspc"].append(info["lnSpc"])
        runs = []
        text_parts = []
        for r in p:
            t = local(r.tag)
            if t == "r":
                rpr = child(r, "a:rPr")
                props = read_run_props(rpr)
                tnode = child(r, "a:t")
                txt = tnode.text if tnode is not None and tnode.text else ""
                text_parts.append(txt)
                runs.append({"text": txt, **props})
                if props.get("sz"):
                    res["sizes"].append(props["sz"])
                if props.get("font"):
                    res["fonts"].append(props["font"])
                if props.get("color"):
                    res["colors"].append((props["color"], props.get("color_alpha")))
                if props.get("spc"):
                    res["spc"].append(props["spc"])
                if props.get("b") in ("1", "true"):
                    res["bolds"] += 1
                res["runs"] += 1
            elif t == "fld":
                rpr = child(r, "a:rPr")
                props = read_run_props(rpr)
                tnode = child(r, "a:t")
                txt = tnode.text if tnode is not None and tnode.text else ""
                text_parts.append(txt)
                runs.append({"text": txt, "field": r.get("type"), **props})
                if props.get("sz"):
                    res["sizes"].append(props["sz"])
                if props.get("font"):
                    res["fonts"].append(props["font"])
                if props.get("color"):
                    res["colors"].append((props["color"], props.get("color_alpha")))
                res["runs"] += 1
                res.setdefault("fields", []).append(r.get("type"))
            elif t == "br":
                text_parts.append("\n")
        txt = "".join(text_parts)
        res["chars"] += len(txt.strip())
        res["paras"].append({"text": txt, "runs": runs, "para": info})
    res["plain"] = "\n".join(pp["text"] for pp in res["paras"] if pp["text"].strip())
    return res


# --------------------------------------------------------------------------- #
# shape walk
# --------------------------------------------------------------------------- #
class Shape:
    __slots__ = ("kind", "name", "sid", "x", "y", "cx", "cy", "rot", "geom",
                 "fill", "line", "effects", "text", "media", "srcRect",
                 "depth", "group_id", "raw")

    def as_dict(self):
        return {k: getattr(self, k) for k in self.__slots__ if k != "raw"}

    @property
    def area(self):
        return max(0, self.cx) * max(0, self.cy)


def walk_shapes(spTree, W, H):
    """Return flat list of Shape with absolute EMU bbox (group transform applied)."""
    out = []

    def rec(node, gmap, depth, gid):
        for el in node:
            t = local(el.tag)
            if t in ("nvGrpSpPr", "grpSpPr"):
                continue
            if t == "AlternateContent":
                # mc:AlternateContent wraps shapes that need a version fallback
                # (e.g. OMML maths boxes).  Take the first mc:Choice, skip the
                # mc:Fallback duplicate -- otherwise the shape is counted twice
                # or not at all.
                for ch in el:
                    if local(ch.tag) == "Choice":
                        rec(ch, gmap, depth, gid)
                        break
                continue
            if t == "grpSp":
                spPr = child(el, "p:grpSpPr")
                xf = read_xfrm(spPr)
                nv = child(el, "p:nvGrpSpPr")
                cnv = child(nv, "p:cNvPr") if nv is not None else None
                sub = GroupMap(xf, gmap)
                myid = cnv.get("id") if cnv is not None else str(len(out))
                rec(el, sub, depth + 1, myid)
                continue
            sh = None
            if t == "sp":
                sh = parse_sp(el, gmap, depth, gid)
            elif t == "pic":
                sh = parse_pic(el, gmap, depth, gid)
            elif t == "graphicFrame":
                sh = parse_gf(el, gmap, depth, gid)
            elif t == "cxnSp":
                sh = parse_cxn(el, gmap, depth, gid)
            elif t == "contentPart":
                sh = Shape()
                sh.kind = "contentPart"
                sh.name = "contentPart"
                sh.sid = "0"
                sh.x = sh.y = sh.cx = sh.cy = 0
                sh.rot = 0
                sh.geom = None
                sh.fill = {"kind": "inherit"}
                sh.line = read_line(None)
                sh.effects = []
                sh.text = read_text(None)
                sh.media = None
                sh.srcRect = None
                sh.depth = depth
                sh.group_id = gid
                sh.raw = el
            if sh is not None:
                out.append(sh)

    rec(spTree, None, 0, None)
    return out


def _bbox(el, gmap):
    spPr = child(el, "p:spPr")
    xf = read_xfrm(spPr)
    if xf is None:
        return None, None
    if gmap is not None:
        x, y, cx, cy = gmap.apply(xf.x, xf.y, xf.cx, xf.cy)
    else:
        x, y, cx, cy = xf.x, xf.y, xf.cx, xf.cy
    return xf, (x, y, cx, cy)


def parse_sp(el, gmap, depth, gid):
    sh = Shape()
    sh.raw = el
    sh.kind = "sp"
    nv = child(el, "p:nvSpPr")
    cnv = child(nv, "p:cNvPr") if nv is not None else None
    sh.name = cnv.get("name") if cnv is not None else ""
    sh.sid = cnv.get("id") if cnv is not None else ""
    spPr = child(el, "p:spPr")
    xf, bb = _bbox(el, gmap)
    if bb is None:
        bb = placeholder_bbox(el)
    if bb is None:
        sh.x = sh.y = sh.cx = sh.cy = 0
        sh.rot = 0
    else:
        sh.x, sh.y, sh.cx, sh.cy = bb
        sh.rot = xf.rot if xf is not None else 0
    g = child(spPr, "a:prstGeom") if spPr is not None else None
    cg = child(spPr, "a:custGeom") if spPr is not None else None
    if g is not None:
        adj = []
        av = child(g, "a:avLst")
        if av is not None:
            for gd in av.findall(q("a:gd")):
                adj.append((gd.get("name"), gd.get("fmla")))
        sh.geom = {"prst": g.get("prst"), "adj": adj}
    elif cg is not None:
        sh.geom = {"prst": "custom", "adj": []}
    else:
        sh.geom = None
    sh.fill = read_fill(spPr)
    sh.line = read_line(spPr)
    sh.effects = read_effects(spPr)
    sh.text = read_text(child(el, "p:txBody"))
    sh.media = None
    sh.srcRect = None
    sh.depth = depth
    sh.group_id = gid
    return sh


def parse_pic(el, gmap, depth, gid):
    sh = Shape()
    sh.raw = el
    sh.kind = "pic"
    nv = child(el, "p:nvPicPr")
    cnv = child(nv, "p:cNvPr") if nv is not None else None
    sh.name = cnv.get("name") if cnv is not None else ""
    sh.sid = cnv.get("id") if cnv is not None else ""
    xf, bb = _bbox(el, gmap)
    if bb is None:
        sh.x = sh.y = sh.cx = sh.cy = 0
        sh.rot = 0
    else:
        sh.x, sh.y, sh.cx, sh.cy = bb
        sh.rot = xf.rot
    spPr = child(el, "p:spPr")
    g = child(spPr, "a:prstGeom") if spPr is not None else None
    sh.geom = {"prst": g.get("prst") if g is not None else "rect", "adj": []}
    sh.fill = read_fill(spPr)
    sh.line = read_line(spPr)
    sh.effects = read_effects(spPr)
    sh.text = read_text(child(el, "p:txBody"))
    bf = child(el, "p:blipFill")
    emb = None
    srcRect = None
    if bf is not None:
        blip = child(bf, "a:blip")
        if blip is not None:
            emb = blip.get(q("r:embed")) or blip.get("r:embed")
        sr = child(bf, "a:srcRect")
        if sr is not None:
            srcRect = {k: attr_int(sr, k, 0) for k in ("l", "t", "r", "b")}
    sh.media = emb
    sh.srcRect = srcRect
    sh.depth = depth
    sh.group_id = gid
    return sh


def parse_cxn(el, gmap, depth, gid):
    sh = Shape()
    sh.raw = el
    sh.kind = "cxnSp"
    nv = child(el, "p:nvCxnSpPr")
    cnv = child(nv, "p:cNvPr") if nv is not None else None
    sh.name = cnv.get("name") if cnv is not None else ""
    sh.sid = cnv.get("id") if cnv is not None else ""
    spPr = child(el, "p:spPr")
    xf, bb = _bbox(el, gmap)
    if bb is None:
        sh.x = sh.y = sh.cx = sh.cy = 0
        sh.rot = 0
    else:
        sh.x, sh.y, sh.cx, sh.cy = bb
        sh.rot = xf.rot
    sh.geom = {"prst": "line", "adj": []}
    sh.fill = {"kind": "none"}
    sh.line = read_line(spPr)
    sh.effects = read_effects(spPr)
    sh.text = read_text(None)
    sh.media = None
    sh.srcRect = None
    sh.depth = depth
    sh.group_id = gid
    return sh


def parse_gf(el, gmap, depth, gid):
    sh = Shape()
    sh.raw = el
    sh.kind = "graphicFrame"
    nv = child(el, "p:nvGraphicFramePr")
    cnv = child(nv, "p:cNvPr") if nv is not None else None
    sh.name = cnv.get("name") if cnv is not None else ""
    sh.sid = cnv.get("id") if cnv is not None else ""
    xf = read_xfrm(None, el)
    if xf is None:
        bb = placeholder_bbox(el)
        if bb is None:
            sh.x = sh.y = sh.cx = sh.cy = 0
            sh.rot = 0
        else:
            sh.x, sh.y, sh.cx, sh.cy = bb
            sh.rot = 0
    else:
        if gmap is not None:
            sh.x, sh.y, sh.cx, sh.cy = gmap.apply(xf.x, xf.y, xf.cx, xf.cy)
        else:
            sh.x, sh.y, sh.cx, sh.cy = xf.x, xf.y, xf.cx, xf.cy
        sh.rot = xf.rot
    gd = el.find(".//" + q("a:graphicData"))
    uri = gd.get("uri") if gd is not None else ""
    sh.geom = {"prst": "graphicFrame", "uri": uri}
    sh.fill = {"kind": "inherit"}
    sh.line = read_line(None)
    sh.effects = []
    sh.text = read_text(None)
    sh.media = None
    sh.srcRect = None
    sh.depth = depth
    sh.group_id = gid
    return sh


# --------------------------------------------------------------------------- #
# deck
# --------------------------------------------------------------------------- #
class Deck:
    def __init__(self, path):
        self.pkg = Package(path)
        self.path = path
        self.pres = self.pkg.xml("ppt/presentation.xml")
        self.pres_rels = self.pkg.rels("ppt/presentation.xml")
        self.sldSz = self._slide_size()
        self.W, self.H = self.sldSz
        self.slides = self._slide_order()
        self.master = self._master()
        self.theme = self._theme()
        self.layout = self._layout()

    def _slide_size(self):
        el = child(self.pres, "p:sldSz") if self.pres is not None else None
        if el is None:
            return 12192000, 6858000
        return attr_int(el, "cx", 12192000), attr_int(el, "cy", 6858000)

    def _slide_order(self):
        out = []
        lst = child(self.pres, "p:sldIdLst")
        if lst is None:
            return out
        for i, sid in enumerate(lst.findall(q("p:sldId")), 1):
            rid = sid.get(q("r:id")) or sid.get("r:id")
            tgt = self.pres_rels.get(rid, (None, None, False))[0]
            if tgt:
                out.append({"n": i, "part": tgt, "sldId": attr_int(sid, "id", 0)})
        return out

    def _master(self):
        for rid, (tgt, typ, ext) in self.pres_rels.items():
            if typ == "slideMaster" and tgt:
                return tgt
        return "ppt/slideMasters/slideMaster1.xml"

    def _layout(self):
        root = self.pkg.xml(self.master)
        if root is None:
            return None
        ids = child(root, "p:sldLayoutIdLst")
        rels = self.pkg.rels(self.master)
        layouts = []
        if ids is not None:
            for lid in ids.findall(q("p:sldLayoutId")):
                rid = lid.get(q("r:id")) or lid.get("r:id")
                tgt = rels.get(rid, (None, None, False))[0]
                if tgt:
                    layouts.append(tgt)
        return layouts

    def _theme(self):
        rels = self.pkg.rels(self.master)
        for rid, (tgt, typ, ext) in rels.items():
            if typ == "theme":
                return tgt
        return "ppt/theme/theme1.xml"


# ---------------- analysis ---------------- #
def _normalise_text(shapes, default_sz, font_scheme, clr_scheme):
    """Fill eff_sz / eff_latin / eff_ea so size+font stats include inherited runs."""
    minor = font_scheme.get("minor", {})
    ea_hans = font_scheme.get("scripts_minor", {}).get("Hans") or minor.get("ea")
    for sh in shapes:
        body = sh.text.get("bodyPr") or {}
        for para in sh.text.get("paras", []):
            dsz = para["para"].get("defSz") or default_sz
            for run in para["runs"]:
                run["eff_sz"] = run.get("sz") or dsz
                f = run.get("font") or {}
                run["eff_latin"] = f.get("latin") or minor.get("latin")
                run["eff_ea"] = f.get("ea") or ea_hans
        sh.text["eff_sizes"] = [r["eff_sz"] for p in sh.text.get("paras", [])
                                for r in p["runs"] if (r.get("text") or "").strip()]


def analyse(path, verbose=True):
    deck = Deck(path)
    pkg = deck.pkg
    W, H = deck.W, deck.H
    AREA = W * H

    # theme
    th = pkg.xml(deck.theme)
    clr_scheme = {}
    font_scheme = {"major": {}, "minor": {}, "scripts_major": {}, "scripts_minor": {}}
    fmt = {}
    if th is not None:
        cs = th.find(".//" + q("a:clrScheme"))
        if cs is not None:
            for c in cs:
                name = local(c.tag)
                for cc in c:
                    val = cc.get("val") or cc.get("lastClr")
                    clr_scheme[name] = {"hex": val, "src": local(cc.tag)}
        fs = th.find(".//" + q("a:fontScheme"))
        if fs is not None:
            for which in ("major", "minor"):
                f = child(fs, "a:%sFont" % which)
                if f is None:
                    continue
                for k in ("latin", "ea", "cs"):
                    e = child(f, "a:" + k)
                    if e is not None:
                        font_scheme[which][k] = e.get("typeface")
                for s in f.findall(q("a:font")):
                    font_scheme["scripts_" + which][s.get("script")] = s.get("typeface")
        fm = th.find(".//" + q("a:fmtScheme"))
        if fm is not None:
            fl = child(fm, "a:fillStyleLst")
            if fl is not None:
                fmts = []
                for e in fl:
                    fmts.append(local(e.tag))
                fmt["fill_style_lst"] = fmts
            ll = child(fm, "a:lnStyleLst")
            if ll is not None:
                fmt["ln_style_lst"] = [(attr_int(x, "w", 0), x.get("cap")) for x in ll]
    # master background / clrMap
    master = pkg.xml(deck.master)
    clr_map = {}
    if master is not None:
        cm = child(master, "p:clrMap")
        if cm is not None:
            clr_map = {k: v for k, v in cm.attrib.items()}

    # default run size from p:presentation/p:defaultTextStyle (lvl1 defRPr)
    default_sz = 2400
    dts = child(deck.pres, "p:defaultTextStyle") if deck.pres is not None else None
    if dts is not None:
        l1 = child(dts, "a:lvl1pPr")
        dr = child(l1, "a:defRPr") if l1 is not None else None
        if dr is not None and dr.get("sz"):
            default_sz = attr_int(dr, "sz", 2400)

    # layout placeholder geometry -> used when a slide placeholder has no xfrm
    ph_bbox = {}
    for lpart in (deck.layout or []):
        lroot = pkg.xml(lpart)
        if lroot is None:
            continue
        for sp in lroot.iter(q("p:sp")):
            nv = child(sp, "p:nvSpPr")
            nvpr = child(nv, "p:nvPr") if nv is not None else None
            ph = child(nvpr, "p:ph") if nvpr is not None else None
            if ph is None:
                continue
            xf = read_xfrm(child(sp, "p:spPr"))
            if xf is None:
                continue
            ph_bbox[ph.get("idx", "0")] = (xf.x, xf.y, xf.cx, xf.cy)
            ph_bbox.setdefault(ph.get("type", "body"), (xf.x, xf.y, xf.cx, xf.cy))
        break
    _CTX["ph_bbox"] = ph_bbox

    # make colour context available to the shape parsers
    _CTX["clrMap"] = clr_map
    _CTX["scheme"] = clr_scheme
    _CTX["default_sz"] = default_sz
    _CTX["theme_latin"] = font_scheme["minor"].get("latin")
    _CTX["theme_ea"] = (font_scheme["scripts_minor"].get("Hans")
                        or font_scheme["minor"].get("ea"))

    slides = []
    for s in deck.slides:
        root = pkg.xml(s["part"])
        if root is None:
            continue
        srels = pkg.rels(s["part"])
        spTree = root.find(".//" + q("p:spTree"))
        shapes = walk_shapes(spTree, W, H) if spTree is not None else []
        _normalise_text(shapes, default_sz, font_scheme, clr_scheme)
        bg = None
        bgroot = child(child(root, "p:cSld"), "p:bg")
        if bgroot is not None:
            bgpr = child(bgroot, "p:bgPr")
            bg = read_fill(bgpr) if bgpr is not None else {"kind": "followMaster"}
        slides.append({"n": s["n"], "part": s["part"], "root": root,
                       "rel": srels, "shapes": shapes, "bg": bg,
                       "w": W, "h": H})

    out = {
        "file": os.path.abspath(path),
        "bytes": os.path.getsize(path),
        "canvas": {
            "cx": W, "cy": H,
            "in": [r2(emu2in(W), 4), r2(emu2in(H), 4)],
            "pt": [r2(W / EMU_PT, 2), r2(H / EMU_PT, 2)],
            "ratio": r2(W / H, 5),
            "ratio_label": ratio_label(W, H),
            "slide_count": len(slides),
        },
        "theme": {"part": deck.theme, "clrScheme": clr_scheme,
                  "fontScheme": font_scheme, "fmt": fmt, "clrMap": clr_map,
                  "master": deck.master, "layouts": deck.layout},
        "slides": slides,
        "n": len(slides),
        "pkg": pkg,
    }
    return out


def ratio_label(w, h):
    g = math.gcd(w, h)
    return "%d:%d" % (w // g, h // g)


# --------------------------------------------------------------------------- #
# statistics
# --------------------------------------------------------------------------- #
def is_deco(sh):
    """Decorative = translucent shape without text, not a picture."""
    if sh.kind != "sp":
        return False
    f = sh.fill or {}
    if f.get("kind") != "solid":
        return False
    a = f.get("alpha")
    if a is None or a > 45000:
        return False
    return not (sh.text.get("chars") or 0)


def cluster1d(values, tol):
    """Group 1-D values whose spread is within tol.  Returns [(center,count,min,max)]."""
    if not values:
        return []
    vals = sorted(values)
    groups = [[vals[0]]]
    for v in vals[1:]:
        if v - groups[-1][0] <= tol:
            groups[-1].append(v)
        else:
            groups.append([v])
    out = []
    for g in groups:
        out.append({"v": sum(g) / len(g), "n": len(g), "min": g[0], "max": g[-1],
                    "in": r2(emu2in(sum(g) / len(g)), 3),
                    "pt": r2(sum(g) / len(g) / EMU_PT, 1)})
    out.sort(key=lambda d: -d["n"])
    return out


def role_of(sh, slide, run):
    """Coarse semantic role of a text run -- for the type scale table."""
    if run.get("field") == "slidenum":
        return "page-number"
    txt = (run.get("text") or "").strip()
    sz = run.get("eff_sz") or run.get("sz") or 0
    W = slide["w"]
    H = slide["h"]
    if sz >= 9000:
        return "section-numeral"
    if sz >= 6000 and sh.y < H * 0.55:
        return "display"
    if sh.y < H * 0.18 and sh.x > W * 0.15:
        return "slide-title"
    if sz >= 4000:
        return "subtitle"
    if re.fullmatch(r"\d{2}", txt):
        return "index-number"
    if sz <= 1400:
        return "caption"
    return "body"


def analyse_stats(d):
    W, H = d["canvas"]["cx"], d["canvas"]["cy"]
    AREA = W * H
    slides = d["slides"]
    S = {}

    # ---------- shape census ----------
    kinds = collections.Counter()
    per_slide = []
    for s in slides:
        k = collections.Counter(sh.kind for sh in s["shapes"])
        kinds.update(k)
        texts = [sh for sh in s["shapes"] if sh.text.get("chars")]
        pics = [sh for sh in s["shapes"] if sh.kind == "pic"]
        content = [sh for sh in s["shapes"] if not is_deco(sh)]
        per_slide.append({
            "n": s["n"],
            "shapes": len(s["shapes"]),
            "kinds": dict(k),
            "chars": sum(sh.text.get("chars", 0) for sh in s["shapes"]),
            "text_shapes": len(texts),
            "pics": len(pics),
            "deco": sum(1 for sh in s["shapes"] if is_deco(sh)),
            "groups": sum(1 for sh in s["shapes"] if sh.depth > 0),
            "max_depth": max([sh.depth for sh in s["shapes"]] or [0]),
            "pic_area": r2(sum(sh.area for sh in pics) / AREA, 4),
            "content_area": r2(sum(sh.area for sh in content if sh.kind != "graphicFrame") / AREA, 4),
        })
    S["shape_census"] = {"kinds": dict(kinds), "per_slide": per_slide,
                         "total_shapes": sum(len(s["shapes"]) for s in slides)}

    # ---------- geometry / grid ----------
    def boxes(pred):
        out = []
        for s in slides:
            for sh in s["shapes"]:
                if pred(sh):
                    out.append((s["n"], sh))
        return out

    content_shapes = [x for x in boxes(lambda sh: not is_deco(sh))]
    text_shapes = [x for x in boxes(lambda sh: sh.text.get("chars"))]
    pic_shapes = [x for x in boxes(lambda sh: sh.kind == "pic")]

    lefts = [sh.x for _, sh in content_shapes if sh.cx > 0]
    tops = [sh.y for _, sh in content_shapes if sh.cy > 0]
    rights = [sh.x + sh.cx for _, sh in content_shapes if sh.cx > 0]
    bottoms = [sh.y + sh.cy for _, sh in content_shapes if sh.cy > 0]

    TOL = int(0.02 * EMU_IN)      # 0.02 in
    grid = {
        "tol_emu": TOL, "tol_in": 0.02,
        "left_clusters": cluster1d(lefts, TOL)[:12],
        "top_clusters": cluster1d(tops, TOL)[:12],
        "right_clusters": cluster1d(rights, TOL)[:10],
        "bottom_clusters": cluster1d(bottoms, TOL)[:10],
        "text_left_clusters": cluster1d([sh.x for _, sh in text_shapes], TOL)[:10],
        "text_top_clusters": cluster1d([sh.y for _, sh in text_shapes], TOL)[:12],
    }

    # safe margin: min distance of non-deco, non-fullbleed content to the edges
    def margins(items):
        ml = min([sh.x for _, sh in items], default=None)
        mt = min([sh.y for _, sh in items], default=None)
        mr = min([W - (sh.x + sh.cx) for _, sh in items], default=None)
        mb = min([H - (sh.y + sh.cy) for _, sh in items], default=None)
        return {"left": ml, "top": mt, "right": mr, "bottom": mb,
                "left_in": r2(emu2in(ml), 3) if ml is not None else None,
                "top_in": r2(emu2in(mt), 3) if mt is not None else None,
                "right_in": r2(emu2in(mr), 3) if mr is not None else None,
                "bottom_in": r2(emu2in(mb), 3) if mb is not None else None}
    grid["margins_all"] = margins(content_shapes)
    grid["margins_text"] = margins(text_shapes)
    grid["margins_photo"] = margins([x for x in pic_shapes])

    # full bleed detection
    fullbleed = []
    for n, sh in pic_shapes:
        cover = sh.area / AREA
        if cover >= 0.92:
            fullbleed.append({"slide": n, "name": sh.name, "cover": r2(cover, 3),
                              "bbox": [r2(emu2in(sh.x), 3), r2(emu2in(sh.y), 3),
                                       r2(emu2in(sh.cx), 3), r2(emu2in(sh.cy), 3)]})
    grid["full_bleed_pics"] = fullbleed

    # column detection: project shape intervals onto x, find gaps
    grid["columns"] = detect_columns(content_shapes, W, H)
    S["grid"] = grid

    # ---------- raw part scan (math / 3d / media refs / flat colour hist) ----------
    raw = {}
    srgb_flat = collections.Counter()
    scheme_flat = collections.Counter()
    grads = []
    feats = {}
    for s_ in slides:
        txt = d["pkg"]._read(s_["part"]) or ""
        raw[s_["n"]] = txt
        for m in re.finditer(r'<a:srgbClr val="([0-9A-Fa-f]{6})"', txt):
            srgb_flat[m.group(1).upper()] += 1
        for m in re.finditer(r'<a:schemeClr val="(\w+)"', txt):
            scheme_flat[m.group(1)] += 1
        for m in re.finditer(r'<a:gradFill[^>]*>(.*?)</a:gradFill>', txt, re.S):
            body = m.group(1)
            stops = [(int(a), b.upper()) for a, b in
                     re.findall(r'<a:gs pos="(\d+)"><a:srgbClr val="([0-9A-Fa-f]{6})"', body)]
            ang = re.search(r'<a:lin ang="(\d+)"', body)
            grads.append({"slide": s_["n"], "stops": stops,
                          "ang": int(ang.group(1)) if ang else None,
                          "path": "path" in body[:80]})
        feats[s_["n"]] = {
            "oMath": len(re.findall(r"<m:oMath", txt)),
            "a14m": len(re.findall(r"<a14:m>", txt)),
            "model3d": len(re.findall(r"am3d:model3d", txt)),
            "video": len(re.findall(r"<p:video>", txt)),
            "audio": len(re.findall(r"<p:audio>", txt)),
            "svg": len(re.findall(r"asvg:svgBlip", txt)),
            "gif": len(re.findall(r"\.gif", txt)),
            "field_slidenum": len(re.findall(r'type="slidenum"', txt)),
            "bangbang": len(re.findall(r'name="!!', txt)),
            "has_timing": "<p:timing>" in txt,
            "transition": len(re.findall(r"<p:transition", txt)),
        }
    S["features"] = feats
    S.setdefault("colors", {})
    S["colors"]["srgb_flat_top"] = srgb_flat.most_common(30)
    S["colors"]["srgb_distinct"] = len(srgb_flat)
    S["colors"]["scheme_flat"] = scheme_flat.most_common(15)
    S["colors"]["gradients"] = grads

    # ---------- colours ----------
    text_colors = collections.Counter()
    shape_solid = collections.Counter()
    line_colors = collections.Counter()
    shadow_colors = collections.Counter()
    alphas = collections.defaultdict(collections.Counter)
    scheme_use = collections.Counter()
    grads_shape = []
    for s in slides:
        for sh in s["shapes"]:
            f = sh.fill or {}
            if f.get("kind") == "solid" and f.get("hex"):
                key = "#" + f["hex"].upper()
                shape_solid[key] += 1
                if f.get("alpha") is not None:
                    alphas[key][f["alpha"]] += 1
                if f.get("scheme"):
                    scheme_use["fill:" + f["hex"]] += 1
            if f.get("kind") == "grad":
                grads_shape.append({"slide": s["n"], "name": sh.name, **f})
            ln = sh.line or {}
            if ln.get("kind") == "solid" and ln.get("hex"):
                line_colors["#" + ln["hex"].upper()] += 1
            for e in sh.effects or []:
                if e.get("hex"):
                    shadow_colors["#" + e["hex"].upper()] += 1
            for para in sh.text.get("paras", []):
                for run in para["runs"]:
                    if run.get("color"):
                        text_colors["#" + run["color"].upper()] += 1
                        if run.get("color_alpha") is not None:
                            alphas["text:" + "#" + run["color"].upper()][run["color_alpha"]] += 1
    # background colours
    bgs = collections.Counter()
    for s in slides:
        bg = s["bg"]
        if bg and bg.get("kind") == "solid" and bg.get("hex"):
            bgs["#" + bg["hex"].upper()] += 1
        elif bg and bg.get("kind") == "grad":
            bgs["grad"] += 1
        else:
            bgs["followMaster"] += 1
    S["colors"].update({
        "text_top": text_colors.most_common(30),
        "shape_fill_top": shape_solid.most_common(30),
        "line_top": line_colors.most_common(20),
        "shadow_top": shadow_colors.most_common(10),
        "background": bgs.most_common(),
        "alphas_by_color": {k: sorted(v.items(), key=lambda x: -x[1])[:8] for k, v in alphas.items()},
        "gradients_shapelevel": grads_shape[:20],
        "n_gradients_shapelevel": len(grads_shape),
        "distinct_text_colors": len(text_colors),
        "distinct_fill_colors": len(shape_solid),
    })

    # ---------- strokes ----------
    lw = collections.Counter()
    lw_by_color = collections.Counter()
    conn = []
    for s in slides:
        for sh in s["shapes"]:
            ln = sh.line or {}
            if ln.get("kind") == "solid" and ln.get("w"):
                lw[ln["w"]] += 1
                lw_by_color[(ln["w"], ln.get("hex"))] += 1
            if sh.kind == "cxnSp":
                conn.append({"slide": s["n"], "name": sh.name, "w": ln.get("w"),
                             "hex": ln.get("hex"),
                             "bbox_in": [r2(emu2in(sh.x), 3), r2(emu2in(sh.y), 3),
                                         r2(emu2in(sh.cx), 3), r2(emu2in(sh.cy), 3)]})
    S["strokes"] = {
        "widths_emu": sorted(lw.items()),
        "widths_pt": [[round(k / EMU_PT, 2), v] for k, v in sorted(lw.items())],
        "by_width_color": [{"w_pt": round(k[0] / EMU_PT, 2), "hex": k[1], "n": v}
                           for k, v in lw_by_color.most_common(12)],
        "connectors": conn,
        "n_connectors": len(conn),
    }

    # ---------- fonts ----------
    explicit = inherited = 0
    roles = {}
    sz_runs = collections.Counter()
    sz_chars = collections.Counter()
    sz_slides = collections.defaultdict(set)
    bold_sz = collections.Counter()
    font_pairs = collections.Counter()
    latin_tf = collections.Counter()
    ea_tf = collections.Counter()
    lnspc = collections.Counter()
    spc_vals = collections.Counter()
    algns = collections.Counter()
    for s in slides:
        for sh in s["shapes"]:
            for para in sh.text.get("paras", []):
                p = para["para"]
                if p.get("lnSpc") is not None and p.get("lnSpcKind") == "pct":
                    lnspc[p["lnSpc"]] += 1
                if p.get("algn"):
                    algns[p["algn"]] += 1
                for run in para["runs"]:
                    sz = run.get("eff_sz") or run.get("sz")
                    if sz:
                        sz_runs[sz] += 1
                        sz_chars[sz] += len(run.get("text") or "")
                        sz_slides[sz].add(s["n"])
                        if run.get("b") in ("1", "true"):
                            bold_sz[sz] += 1
                        if run.get("sz"):
                            explicit += 1
                        else:
                            inherited += 1
                        roles.setdefault(sz, collections.Counter())[role_of(sh, s, run)] += 1
                    f = run.get("font") or {}
                    if f.get("latin"):
                        latin_tf[f["latin"]] += 1
                    if f.get("ea"):
                        ea_tf[f["ea"]] += 1
                    if f.get("latin") or f.get("ea"):
                        font_pairs[(f.get("latin"), f.get("ea"))] += 1
                    if run.get("spc"):
                        spc_vals[run["spc"]] += 1
    S["fonts"] = {
        "sz_runs": sorted(sz_runs.items()),
        "sz_chars": sorted(sz_chars.items()),
        "sz_slides": {k: sorted(v) for k, v in sorted(sz_slides.items())},
        "bold_by_sz": sorted(bold_sz.items()),
        "latin": latin_tf.most_common(20),
        "ea": ea_tf.most_common(20),
        "pairs": [{"latin": k[0], "ea": k[1], "n": v} for k, v in font_pairs.most_common(20)],
        "lnSpc_pct": sorted(lnspc.items()),
        "spc": sorted(spc_vals.items()),
        "algn": algns.most_common(),
        "distinct_sizes": len(sz_runs),
        "explicit_sz_runs": explicit,
        "inherited_sz_runs": inherited,
        "roles_by_size": {str(k): dict(v) for k, v in sorted(roles.items())},
    }
    # type scale ladder in pt
    ladder = []
    for sz, n in sorted(sz_runs.items()):
        ladder.append({"pt": sz / 100.0, "runs": n, "chars": sz_chars[sz],
                       "slides": len(sz_slides[sz]), "bold_runs": bold_sz[sz]})
    S["type_scale"] = ladder

    # ---------- media ----------
    media = media_report(d["pkg"], slides)
    S["media"] = media

    # ---------- motion ----------
    S["motion"] = motion_report(d, d["pkg"])

    # ---------- grouping / families ----------
    S["per_slide"] = per_slide
    S["slides_detail"] = [slide_dump(s) for s in slides]
    return S


def slide_dump(s):
    out = {"n": s["n"], "part": s["part"], "bg": s["bg"], "shapes": []}
    for i, sh in enumerate(s["shapes"]):
        out["shapes"].append({
            "z": i, "name": sh.name, "sid": sh.sid, "kind": sh.kind, "depth": sh.depth,
            "x": sh.x, "y": sh.y, "cx": sh.cx, "cy": sh.cy, "rot": sh.rot,
            "in": [r2(emu2in(sh.x), 3), r2(emu2in(sh.y), 3),
                   r2(emu2in(sh.cx), 3), r2(emu2in(sh.cy), 3)],
            "geom": (sh.geom or {}).get("prst"), "adj": (sh.geom or {}).get("adj"),
            "fill": sh.fill, "line": sh.line, "effects": sh.effects,
            "chars": sh.text.get("chars", 0), "text": sh.text.get("plain", ""),
            "sizes": sh.text.get("eff_sizes", []), "media": sh.media,
            "srcRect": sh.srcRect,
        })
    return out


def detect_columns(content_shapes, W, H):
    """Find x-intervals where shapes concentrate -> column bands."""
    if not content_shapes:
        return {}
    nb = 60
    bw = W / nb
    hist = [0] * nb
    for _, sh in content_shapes:
        a = max(0, int(sh.x / bw))
        b = min(nb - 1, int((sh.x + sh.cx) / bw))
        if sh.cx < W * 0.05:
            continue
        for i in range(a, b + 1):
            hist[i] += 1
    # find valleys
    peaks = [i for i in range(nb) if hist[i] >= max(hist) * 0.5]
    bands = []
    for i in peaks:
        if bands and i - bands[-1][1] <= 1:
            bands[-1][1] = i
        else:
            bands.append([i, i])
    return {"hist": hist, "bands": [{"from_in": r2(b[0] * bw / EMU_IN, 2),
                                     "to_in": r2((b[1] + 1) * bw / EMU_IN, 2),
                                     "n": max(hist[b[0]:b[1] + 1])} for b in bands]}


def image_info(data, ext):
    """Best-effort pixel size / alpha for an image blob."""
    info = {"px": None, "alpha": None, "format": ext}
    try:
        from PIL import Image
        import io
        im = Image.open(io.BytesIO(data))
        info["px"] = list(im.size)
        info["format"] = im.format
        if im.mode in ("RGBA", "LA") or (im.mode == "P" and "transparency" in im.info):
            im2 = im.convert("RGBA")
            amin = im2.getchannel("A").getextrema()[0]
            info["alpha"] = amin < 255
            info["alpha_min"] = amin
        else:
            info["alpha"] = False
        info["mode"] = im.mode
    except Exception:
        pass
    if info["px"] is None and ext in ("emf", "wmf"):
        try:
            if ext == "emf":
                # EMF header: rclFrame at offset 24 as RECTL in 0.01 mm
                l, t, r, b = struct.unpack_from("<iiii", data, 24)
                info["px"] = [int(round((r - l) / 2540 * 96)), int(round((b - t) / 2540 * 96))]
                info["note"] = "rclFrame .01mm -> px@96dpi"
        except Exception:
            pass
    if info["px"] is None and ext == "svg":
        try:
            head = data[:4000].decode("utf-8", "replace")
            m = re.search(r'viewBox="([\d\.\- ]+)"', head)
            if m:
                parts = [float(x) for x in m.group(1).replace(",", " ").split()]
                info["px"] = [round(parts[2]), round(parts[3])]
                info["note"] = "viewBox"
        except Exception:
            pass
    if info["px"] is None and ext == "mp4":
        try:
            info["px"] = mp4_dims(data)
            info["note"] = "tkhd"
        except Exception:
            pass
    if info["px"] is None and ext == "glb":
        try:
            info["px"] = None
            info["note"] = "glb 3d model"
        except Exception:
            pass
    return info


def mp4_dims(data):
    i = 0
    n = len(data)

    def walk(off, end, depth=0):
        while off + 8 <= end and depth < 6:
            size = struct.unpack_from(">I", data, off)[0]
            typ = data[off + 4:off + 8].decode("latin-1")
            hdr = 8
            if size == 1:
                size = struct.unpack_from(">Q", data, off + 8)[0]
                hdr = 16
            if size <= 0:
                return None
            if typ in ("moov", "trak", "mdia"):
                r = walk(off + hdr, off + size, depth + 1)
                if r:
                    return r
            if typ == "tkhd":
                # version 0: width/height at end-8 (16.16 fixed)
                w = struct.unpack_from(">I", data, off + size - 8)[0] / 65536.0
                h = struct.unpack_from(">I", data, off + size - 4)[0] / 65536.0
                if w or h:
                    return [int(round(w)), int(round(h))]
            off += size
        return None
    return walk(0, n)


def media_report(pkg, slides):
    parts = sorted([n for n in pkg.names if n.startswith("ppt/media/")])
    usage = collections.defaultdict(list)
    for s in slides:
        for sh in s["shapes"]:
            if sh.kind == "pic" and sh.media:
                tgt = s["rel"].get(sh.media, (None, None, False))[0]
                if tgt:
                    usage[tgt].append({"slide": s["n"], "name": sh.name,
                                       "bbox_in": [r2(emu2in(sh.x), 3), r2(emu2in(sh.y), 3),
                                                   r2(emu2in(sh.cx), 3), r2(emu2in(sh.cy), 3)],
                                       "cover": r2(sh.area / (slides[0]["w"] * slides[0]["h"]), 4),
                                       "crop": sh.srcRect,
                                       "shadow": [e for e in sh.effects if e["type"] == "outerShdw"],
                                       "geom": (sh.geom or {}).get("prst"),
                                       "line": sh.line})
    items = []
    sizes = []
    for p in parts:
        data = pkg.media_bytes(p)
        ext = p.rsplit(".", 1)[-1].lower()
        info = image_info(data, ext)
        h = hashlib.sha1(data).hexdigest()[:12]
        uses = usage.get(p, [])
        sizes.append(len(data))
        items.append({
            "part": p, "name": os.path.basename(p), "bytes": len(data),
            "kb": r2(len(data) / 1024.0, 1), "ext": ext,
            "content_type": pkg.content_type(p),
            "px": info.get("px"), "alpha": info.get("alpha"),
            "format": info.get("format"), "note": info.get("note"),
            "sha1": h, "uses": len(uses), "slides": [u["slide"] for u in uses],
            "placements": uses,
        })
    by_ext = collections.Counter(i["ext"] for i in items)
    dup = collections.Counter(i["sha1"] for i in items)
    total = sum(sizes)
    items.sort(key=lambda x: -x["bytes"])
    # placement stats over pics actually placed
    covers = [u["cover"] for i in items for u in i["placements"]]
    crops = [u for i in items for u in i["placements"] if u.get("crop") and any(u["crop"].values())]
    shadows = sum(1 for u in covers if True)
    shdw = 0
    borders = 0
    rounded = 0
    for i in items:
        for u in i["placements"]:
            if u["shadow"]:
                shdw += 1
            if (u["line"] or {}).get("kind") == "solid":
                borders += 1
            if u["geom"] not in (None, "rect"):
                rounded += 1
    return {
        "count": len(items),
        "total_bytes": total, "total_mb": r2(total / 1048576.0, 2),
        "by_ext": dict(by_ext),
        "top20_by_bytes": [{k: i[k] for k in ("name", "kb", "ext", "px", "uses")} for i in items[:20]],
        "largest_kb": items[0]["kb"] if items else 0,
        "median_kb": r2(sorted(i["kb"] for i in items)[len(items) // 2], 1) if items else 0,
        "duplicates": {k: v for k, v in dup.items() if v > 1},
        "placements": len(covers),
        "with_shadow": shdw,
        "with_border": borders,
        "non_rect_geom": rounded,
        "cropped": len(crops),
        "cover_hist": cover_hist(covers),
        "alpha_pngs": sum(1 for i in items if i["alpha"]),
        "items": items,
    }


def cover_hist(covers):
    buckets = collections.Counter()
    for c in covers:
        if c >= 0.9:
            buckets["full-bleed >=0.90"] += 1
        elif c >= 0.45:
            buckets["half 0.45-0.90"] += 1
        elif c >= 0.20:
            buckets["third 0.20-0.45"] += 1
        elif c >= 0.05:
            buckets["small 0.05-0.20"] += 1
        else:
            buckets["tiny <0.05"] += 1
    return buckets.most_common()


# --------------------------------------------------------------------------- #
# motion
# --------------------------------------------------------------------------- #

def trajectories(slides):
    """Group same-named shapes across the deck -> continuity runs for morph.

    PowerPoint morph pairs objects between consecutive slides *by name* (unless
    the name starts with '!!').  So a repeated generic name is a continuity
    contract; this function reconstructs those contracts and their motion.
    """
    W = slides[0]["w"] if slides else 12192000
    H = slides[0]["h"] if slides else 6858000
    by_name = collections.defaultdict(list)
    seen = collections.Counter()
    for s in slides:
        for sh in s["shapes"]:
            seen[(s["n"], sh.name)] += 1
            by_name[sh.name].append((s["n"], sh))
    runs = []
    for name, items in by_name.items():
        items.sort(key=lambda t: t[0])
        cur = [items[0]]
        for prev, nxt in zip(items, items[1:]):
            if nxt[0] == prev[0] + 1:
                cur.append(nxt)
            else:
                if len(cur) > 1:
                    runs.append((name, cur))
                cur = [nxt]
        if len(cur) > 1:
            runs.append((name, cur))
    out = []
    for name, run in runs:
        pages = [p for p, _ in run]
        xs = [sh.x for _, sh in run]
        ys = [sh.y for _, sh in run]
        cxs = [sh.cx for _, sh in run]
        cys = [sh.cy for _, sh in run]
        off = [sh for _, sh in run
               if sh.x + sh.cx <= 0 or sh.x >= W or sh.y + sh.cy <= 0 or sh.y >= H]
        out.append({
            "name": name, "kind": run[0][1].kind, "pages": pages,
            "span": len(pages),
            "x_in": [r2(emu2in(v), 3) for v in xs],
            "y_in": [r2(emu2in(v), 3) for v in ys],
            "dx_in": [r2(emu2in(xs[i + 1] - xs[i]), 3) for i in range(len(xs) - 1)],
            "dy_in": [r2(emu2in(ys[i + 1] - ys[i]), 3) for i in range(len(ys) - 1)],
            "sz_scale": [r2(cxs[i + 1] / cxs[i], 3) if cxs[i] else None
                         for i in range(len(cxs) - 1)],
            "offcanvas_pages": [sh for sh in off] and
                               [p for p, sh in run if sh in off],
        })
    out.sort(key=lambda r: (-r["span"], r["pages"][0]))
    return out


def motion_report(d, pkg):
    slides = d["slides"]
    trans = []
    for s in slides:
        root = s["root"]
        info = {"slide": s["n"], "kind": None, "spd": None, "morph_option": None,
                "p14_dur": None, "fallback": None, "adv": None,
                "want_confirm": False}
        # <p:transition> may be in mc:AlternateContent/Choice
        for tr in root.iter(q("p:transition")):
            # skip ones inside mc:Fallback
            anc = []
            info2 = tr
            kind = None
            for c in tr:
                kind = local(c.tag)
            if info["kind"] is None:
                info["kind"] = kind
                info["spd"] = tr.get("spd")
                info["p14_dur"] = tr.get(q("p14:dur"))
                m = None
                for c in tr:
                    if local(c.tag) == "morph":
                        m = c
                if m is not None:
                    info["morph_option"] = m.get("option")
                    for c in m:
                        info["morph_" + local(c.tag)] = dict(c.attrib)
                info["adv"] = tr.get("advTm")
            else:
                info["fallback"] = kind
        # raw attribute dump of the transition element itself
        tr_el = root.find(".//" + q("p:transition"))
        if tr_el is not None:
            info["transition_attrs"] = dict(tr_el.attrib)
        trans.append(info)

    timing = []
    for s in slides:
        root = s["root"]
        t = root.find(".//" + q("p:timing"))
        if t is None:
            timing.append({"slide": s["n"], "has_timing": False})
            continue
        nodes = []
        order = [0]

        def walk(el, depth, ctn_depth=0):
            tag = local(el.tag)
            if tag == "cTn":
                order[0] += 1
                rec = {
                    "i": order[0], "depth": ctn_depth, "id": el.get("id"),
                    "nodeType": el.get("nodeType"), "presetID": el.get("presetID"),
                    "presetClass": el.get("presetClass"), "presetSubtype": el.get("presetSubtype"),
                    "grpId": el.get("grpId"), "dur": el.get("dur"),
                    "fill": el.get("fill"), "restart": el.get("restart"),
                    "spd": el.get("spd"), "accel": el.get("accel"), "decel": el.get("decel"),
                    "autoRev": el.get("autoRev"),
                    "delay": None, "spid": [], "behaviors": [], "parent_chain": [],
                }
                sc = el.find(q("p:stCondLst"))
                if sc is not None:
                    conds = sc.findall(q("p:cond"))
                    rec["delay"] = [c.get("delay") for c in conds]
                # only the targets owned by this node's own behaviours
                for beh in el.findall("./" + q("p:childTnLst") + "/*"):
                    if local(beh.tag) in ("par", "seq"):
                        continue          # wrappers: their cTn owns the targets
                    cb = beh.find(".//" + q("p:cBhvr"))
                    if cb is None:
                        continue
                    tg = cb.find(q("p:tgtEl"))
                    if tg is None:
                        continue
                    for st in tg.findall(q("p:spTgt")):
                        sp = st.get("spid")
                        if sp and sp not in rec["spid"]:
                            rec["spid"].append(sp)
                for beh in el:
                    bt = local(beh.tag)
                    if bt in ("animEffect", "anim", "animMotion", "animRot", "animScale",
                              "set", "cmd", "audio", "video", "animClr"):
                        b = {"type": bt}
                        for k in ("transition", "filter", "by", "from", "to", "calcmode"):
                            if beh.get(k):
                                b[k] = beh.get(k)
                        cb = beh.find(".//" + q("p:cBhvr"))
                        if cb is not None:
                            at = cb.find(q("p:attrNameLst"))
                            if at is not None:
                                b["attrs"] = [x.text for x in at if x.text]
                            ct = cb.find(q("p:cTn"))
                            if ct is not None:
                                b["dur"] = ct.get("dur")
                                b["fill"] = ct.get("fill")
                        rec["behaviors"].append(b)
                nodes.append(rec)
            for ch in el:
                walk(ch, depth + 1, ctn_depth + (1 if tag == "cTn" else 0))

        walk(t, 0)
        # mainSeq / seq info
        seqinfo = {}
        for sq in t.iter(q("p:seq")):
            seqinfo = {"concurrent": sq.get("concurrent"), "nextAc": sq.get("nextAc")}
            break
        bld = [{"spid": b.get("spid"), "grpId": b.get("grpId"), "build": b.get("build")}
               for b in t.iter(q("p:bldP"))]
        shape_ids = {str(sh.sid) for sh in s["shapes"]}
        animated = {sp for nd in nodes for sp in nd["spid"]}
        timing.append({"slide": s["n"], "has_timing": True, "nodes": nodes,
                       "orphan_spids": sorted(animated - shape_ids),
                       "seq": seqinfo, "bldP": bld,
                       "n_nodes": len(nodes),
                       "n_click": sum(1 for nd in nodes if nd["nodeType"] == "clickEffect"),
                       "n_with": sum(1 for nd in nodes if nd["nodeType"] == "withEffect"),
                       "n_after": sum(1 for nd in nodes if nd["nodeType"] == "afterEffect"),
                       "presets": sorted({(nd["presetClass"], nd["presetID"], nd["presetSubtype"])
                                          for nd in nodes if nd["presetID"]})})

    # morph pairing
    pairs = []
    for a, b in zip(slides, slides[1:]):
        amap = {}
        for sh in a["shapes"]:
            amap.setdefault(sh.name, []).append(sh)
        bmap = {}
        for sh in b["shapes"]:
            bmap.setdefault(sh.name, []).append(sh)
        matched = []
        only_names = [n for n in bmap if n in amap]
        for name in only_names:
            for sa, sb in zip(amap[name], bmap[name]):
                dx = sb.x - sa.x
                dy = sb.y - sa.y
                scx = (sb.cx / sa.cx) if sa.cx else None
                scy = (sb.cy / sa.cy) if sa.cy else None
                matched.append({
                    "name": name, "kind": sa.kind,
                    "from": [r2(emu2in(sa.x), 3), r2(emu2in(sa.y), 3)],
                    "to": [r2(emu2in(sb.x), 3), r2(emu2in(sb.y), 3)],
                    "dx_in": r2(emu2in(dx), 3), "dy_in": r2(emu2in(dy), 3),
                    "sx": r2(scx, 3) if scx else None, "sy": r2(scy, 3) if scy else None,
                    "moved": abs(dx) > 9144 or abs(dy) > 9144,
                    "resized": (scx is not None and abs(scx - 1) > 0.02) or
                               (scy is not None and abs(scy - 1) > 0.02),
                })
        pairs.append({
            "from": a["n"], "to": b["n"],
            "matched": len(matched),
            "moved": sum(1 for m in matched if m["moved"]),
            "resized": sum(1 for m in matched if m["resized"]),
            "only_in_a": len(amap) - len(only_names),
            "only_in_b": len(bmap) - len(only_names),
            "items": matched,
        })
    # off-canvas shapes (possible exit trick)
    W, H = d["canvas"]["cx"], d["canvas"]["cy"]
    off = []
    for s in slides:
        for sh in s["shapes"]:
            if sh.kind == "pic" and sh.cx > 0:
                pass
            outside = (sh.x + sh.cx <= 0 or sh.x >= W or sh.y + sh.cy <= 0 or sh.y >= H)
            if outside and sh.area > 0:
                off.append({"slide": s["n"], "name": sh.name, "kind": sh.kind,
                            "bbox_in": [r2(emu2in(sh.x), 2), r2(emu2in(sh.y), 2),
                                        r2(emu2in(sh.cx), 2), r2(emu2in(sh.cy), 2)],
                            "outside": outside})
    traj = trajectories(slides)
    return {
        "transition": trans,
        "timing": timing,
        "trajectories": traj,
        "pages_with_timing": [t["slide"] for t in timing if t["has_timing"]],
        "morph_pairs": pairs,
        "off_canvas": off,
        "n_transitions": len(trans),
        "distinct_effect": dict(collections.Counter(
            str(t.get("kind")) for t in trans)),
        "effects_detail": {" | ".join(str(x) for x in k): v for k, v in
                           collections.Counter(
                               (t.get("kind"), t.get("spd"), t.get("morph_option"),
                                t.get("p14_dur"), t.get("fallback")) for t in trans).items()},
    }


# --------------------------------------------------------------------------- #
# layout families (deterministic rules + optional clustering cross-check)
# --------------------------------------------------------------------------- #
def classify(slide_stat, slides_by_n, canvas, feats=None):
    """Deterministic page-skeleton classifier.

    Order matters: structural pages win over content pages, and math wins over
    pictures because a derivation page may also carry a figure.
    """
    W, H = canvas["cx"], canvas["cy"]
    n = slide_stat["n"]
    s = slides_by_n[n]
    shapes = s["shapes"]
    pics = [sh for sh in shapes if sh.kind == "pic"]
    pic_area = sum(sh.area for sh in pics) / (W * H)
    chars = slide_stat["chars"]
    sizes = sorted({(r.get("eff_sz") or r.get("sz") or 0)
                    for sh in shapes for p in sh.text.get("paras", [])
                    for r in p["runs"]})
    maxsz = max(sizes or [0])
    text = " ".join(sh.text.get("plain", "") for sh in shapes)
    f = (feats or {}).get(n, {})
    n_index = len([1 for sh in shapes for p in sh.text.get("paras", [])
                   for r in p["runs"] if re.fullmatch(r"\d{2}", (r.get("text") or "").strip())
                   and (r.get("eff_sz") or 0) >= 4000])
    has_rule = any(sh.kind == "cxnSp" for sh in shapes)

    fam = None
    why = ""
    if re.search(r"谢谢|Thanks|THANK", text[:20], re.I):
        fam, why = "closing", "thanks-only page"
    elif n_index == 0 and maxsz >= 6000 and chars <= 40 and not pics and n == 1:
        fam, why = "cover", "display type + meta, empty field"
    elif "目录" in text or "CONTENTS" in text.upper():
        fam, why = "agenda", "TOC keyword + index numbers"
    elif maxsz >= 9000:
        fam, why = "section-numeral", ">=90pt numeral"
    elif n_index >= 3 and not pics:
        fam, why = "section-recap", "3 index numbers + section name"
    elif f.get("oMath", 0) >= 4:
        fam, why = "derivation", "%d OMML runs" % f.get("oMath", 0)
    elif len(pics) >= 4:
        fam, why = "collage", "%d pictures" % len(pics)
    elif len(pics) >= 1:
        fam, why = "figure-card", "%d picture(s), %.0f%% area" % (len(pics), pic_area * 100)
    elif chars <= 60:
        fam, why = "claim", "single claim, %d chars" % chars
    else:
        fam, why = "text-block", "%d chars, no figure" % chars
    return {"slide": n, "family": fam, "why": why, "pic_area": r2(pic_area, 3),
            "chars": chars, "max_sz": maxsz, "n_pics": len(pics),
            "n_shapes": len(shapes), "oMath": f.get("oMath", 0)}


def cluster_slides(stats, canvas, k_range=(4, 12)):
    """Agglomerative clustering cross-check on shape-composition features."""
    try:
        import numpy as np
        from sklearn.cluster import AgglomerativeClustering
        from sklearn.metrics import silhouette_score
    except Exception:
        return {"available": False}
    feats = []
    for p in stats["per_slide"]:
        feats.append([
            p["chars"] / 100.0,
            p["pics"],
            p["pic_area"] * 4,
            p["shapes"] / 10.0,
            p["deco"] / 4.0,
            p["text_shapes"] / 6.0,
        ])
    X = np.array(feats, dtype=float)
    best = None
    for k in range(k_range[0], min(k_range[1], len(X) - 1) + 1):
        try:
            lab = AgglomerativeClustering(n_clusters=k, linkage="ward").fit_predict(X)
        except Exception:
            continue
        if len(set(lab)) < 2:
            continue
        try:
            sil = silhouette_score(X, lab)
        except Exception:
            sil = -1
        if best is None or sil > best["silhouette"]:
            best = {"k": k, "silhouette": round(float(sil), 3),
                    "labels": [int(x) for x in lab]}
    if best is None:
        return {"available": True, "best": None}
    groups = collections.defaultdict(list)
    for i, l in enumerate(best["labels"], 1):
        groups[l].append(i)
    best["groups"] = {str(k): v for k, v in sorted(groups.items(), key=lambda x: -len(x[1]))}
    return {"available": True, "best": best}


# --------------------------------------------------------------------------- #
# QA findings
# --------------------------------------------------------------------------- #
def luminance(hexstr):
    h = hexstr.lstrip("#")
    if len(h) != 6:
        return None
    vals = []
    for i in (0, 2, 4):
        c = int(h[i:i + 2], 16) / 255.0
        vals.append(c / 12.92 if c <= 0.04045 else ((c + 0.055) / 1.055) ** 2.4)
    return 0.2126 * vals[0] + 0.7152 * vals[1] + 0.0722 * vals[2]


def contrast(c1, c2):
    l1, l2 = luminance(c1), luminance(c2)
    if l1 is None or l2 is None:
        return None
    hi, lo = max(l1, l2), min(l1, l2)
    return (hi + 0.05) / (lo + 0.05)


def qa_findings(d, stats):
    W, H = d["canvas"]["cx"], d["canvas"]["cy"]
    slides = {s["n"]: s for s in d["slides"]}
    out = {"tiny_text": [], "dense": [], "low_contrast": [], "off_canvas": [],
           "dup_animation": [], "no_margin": [], "overlap_text_pic": []}
    for p in stats["per_slide"]:
        n = p["n"]
        s = slides[n]
        runs = []
        for sh in s["shapes"]:
            for para in sh.text.get("paras", []):
                for r in para["runs"]:
                    if r.get("sz") and (r.get("text") or "").strip():
                        runs.append((r["sz"], r.get("text"), r.get("color"), sh))
        tiny = [r for r in runs if r[0] <= 1200]
        if tiny:
            out["tiny_text"].append({"slide": n, "n": len(tiny),
                                     "sizes": sorted({r[0] for r in tiny}),
                                     "sample": [r[1] for r in tiny[:4]]})
        if p["chars"] >= 180:
            out["dense"].append({"slide": n, "chars": p["chars"],
                                 "min_sz": min([r[0] for r in runs], default=None),
                                 "max_sz": max([r[0] for r in runs], default=None)})
        # contrast against white bg
        worst = None
        for sz, txt, col, sh in runs:
            if not col:
                continue
            c = contrast("#" + col, "#FFFFFF")
            if c is None:
                continue
            if worst is None or c < worst[0]:
                worst = (c, col, txt[:20], sz)
        if worst and worst[0] < 3.0:
            out["low_contrast"].append({"slide": n, "ratio": r2(worst[0], 2),
                                        "color": "#" + worst[1], "text": worst[2],
                                        "sz": worst[3]})
    for s in d["slides"]:
        for sh in s["shapes"]:
            if sh.area <= 0:
                continue
            if sh.x >= W or sh.y >= H or sh.x + sh.cx <= 0 or sh.y + sh.cy <= 0:
                # 05 §4.3 允许把对象移到画布外让 Morph 把它推走；那种对象必须带
                # !!scene- 前缀（有意退场），否则就是意外溢出。两者混在一起报，
                # 会让人以为所有画布外对象都是 bug。
                staged = str(sh.name).startswith("!!scene-")
                out["off_canvas"].append({"slide": s["n"], "name": sh.name, "kind": sh.kind,
                                          "staged": staged,
                                          "bbox_in": [r2(emu2in(sh.x), 2), r2(emu2in(sh.y), 2),
                                                      r2(emu2in(sh.cx), 2), r2(emu2in(sh.cy), 2)]})
    # duplicated decorative shapes: same geom+alpha+size repeated per page
    deco_sig = collections.Counter()
    for s in d["slides"]:
        for sh in s["shapes"]:
            if is_deco(sh):
                deco_sig[(sh.geom["prst"] if sh.geom else None, sh.fill.get("alpha"),
                          sh.cx, sh.cy)] += 1
    out["deco_signatures"] = [{"geom": k[0], "alpha": k[1], "cx_in": r2(emu2in(k[2]), 2),
                               "cy_in": r2(emu2in(k[3]), 2), "n": v}
                              for k, v in deco_sig.most_common(20)]
    # animation redundancy: clicks vs pages
    t = stats["motion"]["timing"]
    out["timing_pages"] = [{"slide": x["slide"], "nodes": x["n_nodes"],
                            "click": x["n_click"], "with": x["n_with"],
                            "after": x["n_after"]} for x in t if x.get("has_timing")]
    return out


# --------------------------------------------------------------------------- #
# tokens
# --------------------------------------------------------------------------- #
def build_tokens(d, stats):
    W, H = d["canvas"]["cx"], d["canvas"]["cy"]
    g = stats["grid"]
    C = stats["colors"]
    F = stats["fonts"]
    ladder = stats["type_scale"]

    def top(dct, k=1):
        return dct[:k]

    pal = {}
    pal["ink"] = C["text_top"][0][0] if C["text_top"] else None
    pal["accent"] = C["shape_fill_top"][0][0] if C["shape_fill_top"] else None
    tokens = {
        "meta": {
            "source": os.path.basename(d["file"]),
            "generated_by": "probe_deck.py",
            "slide_count": d["n"],
            "schema": "acadeck.reference_tokens/1",
        },
        "canvas": {
            "width_emu": W, "height_emu": H,
            "width_in": r2(emu2in(W), 3), "height_in": r2(emu2in(H), 3),
            "width_pt": r2(W / EMU_PT, 1), "height_pt": r2(H / EMU_PT, 1),
            "ratio": d["canvas"]["ratio_label"],
            "emu_per_inch": EMU_IN, "emu_per_pt": EMU_PT,
        },
        "grid": {
            "margin_left_emu": g["margins_all"]["left"],
            "margin_top_emu": g["margins_all"]["top"],
            "margin_right_emu": g["margins_all"]["right"],
            "margin_bottom_emu": g["margins_all"]["bottom"],
            "margin_left_in": g["margins_all"]["left_in"],
            "margin_top_in": g["margins_all"]["top_in"],
            "margin_right_in": g["margins_all"]["right_in"],
            "margin_bottom_in": g["margins_all"]["bottom_in"],
            "text_left_clusters_in": [[c["in"], c["n"]] for c in g["text_left_clusters"][:8]],
            "text_top_clusters_in": [[c["in"], c["n"]] for c in g["text_top_clusters"][:8]],
            "left_clusters_in": [[c["in"], c["n"]] for c in g["left_clusters"][:8]],
            "column_bands_in": g["columns"].get("bands", []),
        },
        "palettes": {
            "theme_clrScheme": {k: v["hex"] for k, v in d["theme"]["clrScheme"].items()},
            "theme_name": None,
            "text_top": [{"hex": h, "n": n} for h, n in C["text_top"][:12]],
            "fill_top": [{"hex": h, "n": n} for h, n in C["shape_fill_top"][:12]],
            "line_top": [{"hex": h, "n": n} for h, n in C["line_top"][:8]],
            "background": [{"hex": h, "n": n} for h, n in C["background"][:4]],
            "alpha_steps": C["alphas_by_color"],
            "gradients": C["gradients"],
            "n_gradients": len(C.get("gradients", [])),
        },
        "fonts": {
            "theme_major": d["theme"]["fontScheme"]["major"],
            "theme_minor": d["theme"]["fontScheme"]["minor"],
            "latin_top": F["latin"][:6],
            "ea_top": F["ea"][:6],
            "pairs": F["pairs"][:6],
            "lnSpc_pct": F["lnSpc_pct"],
            "spc": F["spc"],
            "algn": F["algn"],
        },
        "type_scale": {
            "ladder": [{"pt": x["pt"], "runs": x["runs"], "slides": x["slides"],
                        "bold_runs": x["bold_runs"]} for x in ladder],
            "roles": {},   # filled by the human report
        },
        "layout_families": [],   # filled by caller
        "media_rules": {
            "count": stats["media"]["count"],
            "by_ext": stats["media"]["by_ext"],
            "total_mb": stats["media"]["total_mb"],
            "cover_hist": stats["media"]["cover_hist"],
            "with_shadow": stats["media"]["with_shadow"],
            "with_border": stats["media"]["with_border"],
            "cropped": stats["media"]["cropped"],
            "alpha_pngs": stats["media"]["alpha_pngs"],
        },
        "motion_rules": {
            "n_transitions": stats["motion"]["n_transitions"],
            "transition_kinds": stats["motion"]["distinct_effect"],
            "pages_with_timing": stats["motion"]["pages_with_timing"],
            "morph_pairs_summary": [{"from": p["from"], "to": p["to"],
                                     "matched": p["matched"], "moved": p["moved"],
                                     "resized": p["resized"]}
                                    for p in stats["motion"]["morph_pairs"]],
        },
        "do": [], "dont": [],
    }
    return tokens


# --------------------------------------------------------------------------- #
# human summary
# --------------------------------------------------------------------------- #
def human_summary(d, stats, out=sys.stdout):
    p = lambda *a: print(*a, file=out)
    W, H = d["canvas"]["cx"], d["canvas"]["cy"]
    p("=" * 78)
    p("DECK:", os.path.basename(d["file"]), " %.2f MB" % (d["bytes"] / 1048576.0))
    p("canvas: %d x %d EMU = %.3f x %.3f in (%s)  slides=%d"
      % (W, H, W / EMU_IN, H / EMU_IN, d["canvas"]["ratio_label"], d["n"]))
    p("theme:", d["theme"]["part"], " clrScheme:", d["theme"]["clrScheme"])
    p("theme fonts:", d["theme"]["fontScheme"]["major"], d["theme"]["fontScheme"]["minor"])
    p("layouts:", d["theme"]["layouts"])
    p("-" * 78)
    sc = stats["shape_census"]
    p("shapes total:", sc["total_shapes"], dict(sc["kinds"]))
    p("per-slide shapes: min %d / median %d / max %d"
      % (min(x["shapes"] for x in sc["per_slide"]),
         sorted(x["shapes"] for x in sc["per_slide"])[len(sc["per_slide"]) // 2],
         max(x["shapes"] for x in sc["per_slide"])))
    p("-" * 78)
    g = stats["grid"]
    p("margins (non-deco): L %.3f T %.3f R %.3f B %.3f in"
      % (g["margins_all"]["left_in"] or -1, g["margins_all"]["top_in"] or -1,
         g["margins_all"]["right_in"] or -1, g["margins_all"]["bottom_in"] or -1))
    p("margins (text only): L %.3f T %.3f R %.3f B %.3f in"
      % (g["margins_text"]["left_in"] or -1, g["margins_text"]["top_in"] or -1,
         g["margins_text"]["right_in"] or -1, g["margins_text"]["bottom_in"] or -1))
    for key in ("text_left_clusters", "text_top_clusters"):
        p(key, [(c["in"], c["n"]) for c in g[key][:8]])
    p("column bands:", g["columns"].get("bands"))
    p("full-bleed pics:", len(g["full_bleed_pics"]))
    p("-" * 78)
    C = stats["colors"]
    p("text colours top:", C["text_top"][:8])
    p("fill colours top:", C["shape_fill_top"][:8])
    p("line colours top:", C["line_top"][:5])
    p("backgrounds:", C["background"])
    p("gradients:", len(C.get("gradients", [])))
    p("-" * 78)
    F = stats["fonts"]
    p("type ladder (pt:runs):", [(x["pt"], x["runs"]) for x in stats["type_scale"]])
    p("latin:", F["latin"][:4])
    p("ea:", F["ea"][:4])
    p("lnSpc:", F["lnSpc_pct"])
    p("spc:", F["spc"])
    p("algn:", F["algn"])
    p("-" * 78)
    M = stats["media"]
    p("media: %d files, %.2f MB, by_ext %s" % (M["count"], M["total_mb"], M["by_ext"]))
    p("  cover_hist:", M["cover_hist"])
    p("  shadow:%d border:%d cropped:%d alpha_png:%d nonrect:%d"
      % (M["with_shadow"], M["with_border"], M["cropped"], M["alpha_pngs"], M["non_rect_geom"]))
    p("  top5:", [(i["name"], i["kb"], i["px"]) for i in M["top20_by_bytes"][:5]])
    p("-" * 78)
    MO = stats["motion"]
    p("transitions:", MO["distinct_effect"], MO["effects_detail"])
    p("pages with timing:", MO["pages_with_timing"])
    p("morph pairs matched per transition:", [(x["from"], x["to"], x["matched"], x["moved"])
                                              for x in MO["morph_pairs"]][:10], "...")
    staged = [x for x in MO["off_canvas"] if x.get("staged")]
    leaked = [x for x in MO["off_canvas"] if not x.get("staged")]
    p("off-canvas shapes:", len(MO["off_canvas"]),
      f"(有意退场 !!scene- {len(staged)} / 意外溢出 {len(leaked)})")
    p("=" * 78)


# --------------------------------------------------------------------------- #
# motion trace markdown
# --------------------------------------------------------------------------- #
def motion_trace_md(d, stats):
    MO = stats["motion"]
    L = []
    A = L.append
    A("# Motion trace -- %s\n" % os.path.basename(d["file"]))
    A("Canvas %d x %d EMU. Slides: %d.\n" % (d["canvas"]["cx"], d["canvas"]["cy"], d["n"]))
    A("## 1. Transitions\n")
    A("| slide | transition element | spd | morph option | p14:dur | fallback |")
    A("|---|---|---|---|---|---|")
    for t in MO["transition"]:
        A("| %d | %s | %s | %s | %s | %s |" % (t["slide"], t.get("kind"), t.get("spd"),
                                               t.get("morph_option"), t.get("p14_dur"),
                                               t.get("fallback")))
    A("\n## 2. Timing trees\n")
    for t in MO["timing"]:
        if not t.get("has_timing"):
            continue
        A("### slide %d  (%d nodes, click=%d with=%d after=%d)\n"
          % (t["slide"], t["n_nodes"], t["n_click"], t["n_with"], t["n_after"]))
        A("```")
        for nd in t["nodes"]:
            if nd["nodeType"] or nd["presetID"]:
                pad = "  " * nd["depth"]
                bits = []
                if nd["nodeType"]:
                    bits.append(nd["nodeType"])
                if nd["presetID"]:
                    bits.append("preset=%s/%s/%s" % (nd["presetClass"], nd["presetID"],
                                                     nd["presetSubtype"]))
                if nd["delay"]:
                    bits.append("delay=%s" % ",".join(str(x) for x in nd["delay"]))
                if nd["dur"]:
                    bits.append("dur=%s" % nd["dur"])
                if nd["spid"]:
                    bits.append("spid=%s" % ",".join(nd["spid"]))
                if nd["behaviors"]:
                    bits.append("beh=%s" % ",".join(b["type"] for b in nd["behaviors"]))
                A("%s%s" % (pad, " ".join(bits)))
        A("```\n")
    A("## 3. Morph pairing (name-matched between consecutive slides)\n")
    A("| pair | matched | moved | resized |")
    A("|---|---|---|---|")
    for p in MO["morph_pairs"]:
        A("| %d->%d | %d | %d | %d |" % (p["from"], p["to"], p["matched"], p["moved"],
                                         p["resized"]))
    return "\n".join(L)


# --------------------------------------------------------------------------- #
def main(argv=None):
    ap = argparse.ArgumentParser(description="Statistical forensics for a .pptx design system")
    ap.add_argument("pptx")
    ap.add_argument("--json", help="write full stats json")
    ap.add_argument("--tokens", help="write curated token json")
    ap.add_argument("--trace", help="write per-page motion markdown")
    ap.add_argument("--quiet", action="store_true")
    args = ap.parse_args(argv)

    d = analyse(args.pptx)
    stats = analyse_stats(d)
    stats["families"] = {
        "rules": [classify(p, {s["n"]: s for s in d["slides"]}, d["canvas"], stats["features"])
                  for p in stats["per_slide"]],
    }
    stats["families"]["clusters"] = cluster_slides(stats, d["canvas"])
    stats["qa"] = qa_findings(d, stats)

    if not args.quiet:
        human_summary(d, stats)
    if args.json:
        dump = json.loads(json.dumps(stats, default=str))
        dump["canvas"] = d["canvas"]
        dump["theme"] = {"clrScheme": d["theme"]["clrScheme"],
                         "fontScheme": d["theme"]["fontScheme"],
                         "fmt": d["theme"]["fmt"], "clrMap": d["theme"]["clrMap"],
                         "layouts": d["theme"]["layouts"]}
        with open(args.json, "w", encoding="utf-8") as f:
            json.dump(dump, f, ensure_ascii=False, indent=1)
        if not args.quiet:
            print("wrote", args.json)
    if args.tokens:
        tok = build_tokens(d, stats)
        with open(args.tokens, "w", encoding="utf-8") as f:
            json.dump(tok, f, ensure_ascii=False, indent=1)
        if not args.quiet:
            print("wrote", args.tokens)
    if args.trace:
        with open(args.trace, "w", encoding="utf-8") as f:
            f.write(motion_trace_md(d, stats))
        if not args.quiet:
            print("wrote", args.trace)
    return stats


if __name__ == "__main__":
    main()
