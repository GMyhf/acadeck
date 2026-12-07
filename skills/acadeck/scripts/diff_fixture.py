#!/usr/bin/env python
"""Build the two-page deck pair that the S6.5 diff regression runs on.

Why this exists
---------------
The read-back protocol ("the user edited the deck, tell me exactly what
changed") needs a regression that reproduces *a human edit* -- one title
rewritten, one picture nudged -- without PowerPoint, without COM, and without
committing a binary fixture.

This builds two ``.pptx`` **packages** out of a small checked-in spec
(``diff_sample.json``) by rewriting XML inside a real template's package: the
slides, their layout reference and one small picture are ours, everything else
(master, layouts, theme) is the template's, so the result is a genuine deck that
any reader treats as such. Content is byte-stable across runs.

It is a **test fixture**, not an authoring path: real decks are built page by
page through COM (``page_session.py``).

Variants exist to exercise the documented pairing rules:

==============  =====================================================
``base``        ids and names unchanged
``renumbered``  ids +100, names kept        -> diff must pair ``by_name``
``renamed``     ids +100 and names prefixed -> diff must pair ``by_position``
==============  =====================================================

Each spec page names a layout *type* (``title`` / ``blank``); the builder finds
that layout inside the template package, so the slides carry a real layout
reference instead of a dangling one.

Usage
-----
    python diff_fixture.py --spec diff_sample.json --out-dir work/difftest
    python diff_fixture.py --spec diff_sample.json --out-dir DIR --variant renamed

Exit codes: 0 ok, 2 the spec or the template cannot be read.
"""
from __future__ import annotations

import argparse
import copy
import json
import posixpath
import re
import struct
import sys
import tempfile
import zipfile
import zlib
from pathlib import Path
from xml.sax.saxutils import escape as xesc

from lxml import etree

HERE = Path(__file__).resolve().parent
SKILL = HERE.parent
P = "http://schemas.openxmlformats.org/presentationml/2006/main"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG = "http://schemas.openxmlformats.org/package/2006/relationships"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
EMU_PT = 12700
NS_DECL = (f'xmlns:a="{A}" xmlns:r="{R}" xmlns:p="{P}"')
CONTENT_TYPES = ("http://schemas.openxmlformats.org/package/2006/content-types")


class FixtureError(Exception):
    """The spec or the template could not be used."""


def _force_utf8_stdout() -> None:
    for stream in (sys.stdout, sys.stderr):
        enc = (getattr(stream, "encoding", "") or "").lower().replace("-", "")
        if enc != "utf8":
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")  # type: ignore[union-attr]
            except (AttributeError, ValueError):
                pass


def png_bytes(width: int = 4, height: int = 4, rgb: tuple[int, int, int] = (47, 107, 79)) -> bytes:
    """A deterministic solid PNG -- no Pillow, no binary blob in the repo."""
    raw = b"".join(b"\x00" + bytes(rgb) * width for _ in range(height))

    def chunk(tag: bytes, data: bytes) -> bytes:
        return (struct.pack(">I", len(data)) + tag + data
                + struct.pack(">I", zlib.crc32(tag + data) & 0xFFFFFFFF))

    ihdr = struct.pack(">IIBBBBB", width, height, 8, 2, 0, 0, 0)
    return (b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", ihdr)
            + chunk(b"IDAT", zlib.compress(raw)) + chunk(b"IEND", b""))


# --------------------------------------------------------------------------- #
# package plumbing
# --------------------------------------------------------------------------- #
def slide_parts(zf: zipfile.ZipFile) -> list[str]:
    names = [n for n in zf.namelist() if re.fullmatch(r"ppt/slides/slide\d+\.xml", n)]
    fallback = sorted(names, key=lambda n: int(re.search(r"(\d+)", Path(n).stem).group(1)))  # type: ignore[union-attr]
    try:
        pres = etree.fromstring(zf.read("ppt/presentation.xml"))
        rels = etree.fromstring(zf.read("ppt/_rels/presentation.xml.rels"))
    except (KeyError, etree.XMLSyntaxError):
        return fallback
    target_by_id = {}
    for rel in rels.iter(f"{{{PKG}}}Relationship"):
        target = (rel.get("Target") or "").lstrip("/")
        target_by_id[rel.get("Id")] = target if target.startswith("ppt/") else "ppt/" + target
    ordered = []
    lst = pres.find(f"{{{P}}}sldIdLst")
    if lst is not None:
        for sid in lst:
            part = target_by_id.get(sid.get(f"{{{R}}}id"), "")
            if part in names:
                ordered.append(part)
    return ordered or fallback


def rels_of(zf: zipfile.ZipFile, part: str) -> list[dict]:
    rel_part = _rels_part(part)
    if rel_part not in zf.namelist():
        return []
    root = etree.fromstring(zf.read(rel_part))
    return [{"id": rel.get("Id"), "type": rel.get("Type"), "target": rel.get("Target"),
             "mode": rel.get("TargetMode")}
            for rel in root.iter(f"{{{PKG}}}Relationship")]


def _rels_part(part: str) -> str:
    """``ppt/slides/slide1.xml`` -> ``ppt/slides/_rels/slide1.xml.rels``.

    Package paths are always POSIX: building them with ``pathlib`` on Windows
    yields backslashes and the lookup silently finds nothing (which cost one
    debugging round here).
    """
    directory, name = posixpath.split(part)
    return posixpath.join(directory, "_rels", name + ".rels")


def resolve_target(owner_part: str, target: str) -> str:
    if target.startswith("/"):
        return target.lstrip("/")
    return posixpath.normpath(posixpath.join(posixpath.dirname(owner_part), target))


def rels_xml(rels: list[dict]) -> bytes:
    items = "".join(
        f'<Relationship Id="{r["id"]}" Type="{r["type"]}" Target="{r["target"]}"'
        + (f' TargetMode="{r["mode"]}"' if r.get("mode") else "") + "/>"
        for r in rels)
    return (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<Relationships xmlns="{REL_NS}">{items}</Relationships>').encode("utf-8")


def layout_part(zf: zipfile.ZipFile, want: str) -> str:
    """Find a slide layout by its declared type: ``title`` / ``blank`` / ..."""
    for name in sorted(zf.namelist()):
        if not re.fullmatch(r"ppt/slideLayouts/slideLayout\d+\.xml", name):
            continue
        root = etree.fromstring(zf.read(name))
        if (root.get("type") or "").lower() == want.lower():
            return name
    raise FixtureError(f"template has no slide layout of type {want!r}")


# --------------------------------------------------------------------------- #
# slide XML
# --------------------------------------------------------------------------- #
def _emu(pt: float) -> int:
    return int(round(float(pt) * EMU_PT))


def _xfrm(box_pt) -> str:
    x, y, w, h = (float(v) for v in box_pt)
    return (f'<a:xfrm><a:off x="{_emu(x)}" y="{_emu(y)}"/>'
            f'<a:ext cx="{_emu(w)}" cy="{_emu(h)}"/></a:xfrm>')


def _run_props(el: dict) -> str:
    attrs = ' lang="zh-CN" dirty="0"'
    if el.get("size_pt"):
        attrs += f' sz="{int(round(float(el["size_pt"]) * 100))}"'
    if el.get("bold"):
        attrs += ' b="1"'
    inner = ""
    if el.get("color"):
        inner = f'<a:solidFill><a:srgbClr val="{el["color"]}"/></a:solidFill>'
    return f"<a:rPr{attrs}>{inner}</a:rPr>"


def _fill_xml(el: dict) -> str:
    if el.get("fill"):
        return f'<a:solidFill><a:srgbClr val="{el["fill"]}"/></a:solidFill>'
    if el.get("fill") == "":
        return "<a:noFill/>"
    return ""


def _line_xml(el: dict) -> str:
    if el.get("line_pt") is None and not el.get("line_color"):
        return ""
    attrs = f' w="{_emu(float(el.get("line_pt") or 1.0))}"'
    fill = (f'<a:solidFill><a:srgbClr val="{el["line_color"]}"/></a:solidFill>'
            if el.get("line_color") else "")
    return f"<a:ln{attrs}>{fill}</a:ln>"


def _sp_xml(el: dict) -> str:
    ph = f'<p:ph type="{el["placeholder"]}"/>' if el.get("placeholder") else ""
    paras = []
    for line in (el.get("text") or "").split("\n"):
        paras.append(f'<a:p><a:r>{_run_props(el)}<a:t>{xesc(line)}</a:t></a:r></a:p>'
                     if line else "<a:p/>")
    body = (f'<p:txBody><a:bodyPr wrap="square"/><a:lstStyle/>{"".join(paras)}</p:txBody>')
    return (f'<p:sp><p:nvSpPr><p:cNvPr id="{el["shape_id"]}" name="{xesc(el["name"])}"/>'
            f'<p:cNvSpPr txBox="1"/><p:nvPr>{ph}</p:nvPr></p:nvSpPr>'
            f'<p:spPr>{_xfrm(el["bbox_pt"])}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
            f'{_fill_xml(el)}{_line_xml(el)}</p:spPr>{body}</p:sp>')


def _cxn_sp_xml(el: dict) -> str:
    return (f'<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="{el["shape_id"]}" name="{xesc(el["name"])}"/>'
            f'<p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr>'
            f'<p:spPr>{_xfrm(el["bbox_pt"])}'
            f'<a:prstGeom prst="line"><a:avLst/></a:prstGeom>{_line_xml(el)}</p:spPr></p:cxnSp>')


def _pic_xml(el: dict, rid: str) -> str:
    return (f'<p:pic><p:nvPicPr><p:cNvPr id="{el["shape_id"]}" name="{xesc(el["name"])}"/>'
            f'<p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>'
            f'<p:blipFill><a:blip r:embed="{rid}"/><a:stretch><a:fillRect/></a:stretch>'
            f'</p:blipFill><p:spPr>{_xfrm(el["bbox_pt"])}'
            f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>')


def _table_xml(el: dict) -> str:
    rows = el.get("rows") or [["A", "B"], ["1", "2"]]
    cols = max(len(r) for r in rows)
    width = _emu(float(el["bbox_pt"][2]) / cols)
    height = _emu(float(el["bbox_pt"][3]) / len(rows))
    grid = "".join(f'<a:gridCol w="{width}"/>' for _ in range(cols))
    trs = []
    for row in rows:
        tcs = []
        for cell in list(row) + [""] * (cols - len(row)):
            tcs.append('<a:tc><a:txBody><a:bodyPr/><a:lstStyle/>'
                       f'<a:p><a:r><a:rPr lang="zh-CN" sz="1400"/>'
                       f'<a:t>{xesc(str(cell))}</a:t></a:r></a:p></a:txBody>'
                       '<a:tcPr/></a:tc>')
        trs.append(f'<a:tr h="{height}">{"".join(tcs)}</a:tr>')
    return (f'<p:graphicFrame><p:nvGraphicFramePr>'
            f'<p:cNvPr id="{el["shape_id"]}" name="{xesc(el["name"])}"/>'
            f'<p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>'
            f'<p:xfrm><a:off x="{_emu(float(el["bbox_pt"][0]))}" '
            f'y="{_emu(float(el["bbox_pt"][1]))}"/>'
            f'<a:ext cx="{_emu(float(el["bbox_pt"][2]))}" '
            f'cy="{_emu(float(el["bbox_pt"][3]))}"/></p:xfrm>'
            f'<a:graphic><a:graphicData '
            f'uri="http://schemas.openxmlformats.org/drawingml/2006/table">'
            f'<a:tbl><a:tblPr firstRow="1" bandRow="1"/><a:tblGrid>{grid}</a:tblGrid>'
            f'{"".join(trs)}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>')


def render_slide_xml(page: dict, image_rid: str | None) -> bytes:
    shapes = []
    for el in page["elements"]:
        kind = el["kind"]
        if kind == "text":
            shapes.append(_sp_xml(el))
        elif kind == "line":
            shapes.append(_cxn_sp_xml(el))
        elif kind == "picture":
            if image_rid is None:
                raise FixtureError("a picture element needs the image relationship")
            shapes.append(_pic_xml(el, image_rid))
        elif kind == "table":
            shapes.append(_table_xml(el))
        else:
            raise FixtureError(f"unknown fixture element kind {kind!r}")
    return (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<p:sld {NS_DECL}><p:cSld><p:spTree>'
            f'<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
            f'<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/>'
            f'<a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
            f'{"".join(shapes)}</p:spTree></p:cSld>'
            f'<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>').encode("utf-8")


# --------------------------------------------------------------------------- #
# spec handling
# --------------------------------------------------------------------------- #
def apply_ops(pages: list[dict], ops: list[dict]) -> list[dict]:
    """Apply the "what the human did" ops to a copy of the pages."""
    out = copy.deepcopy(pages)
    for op in ops:
        page = next((p for p in out if p["page"] == op["page"]), None)
        if page is None:
            raise FixtureError(f"op targets page {op['page']}, which the spec has not")
        el = next((e for e in page["elements"] if e["name"] == op["name"]), None)
        if el is None:
            raise FixtureError(f"op targets {op['name']!r} on page {op['page']}, not found")
        if op["op"] == "set_text":
            el["text"] = op["text"]
        elif op["op"] == "move":
            box = list(el["bbox_pt"])
            box[0] = round(box[0] + float(op.get("dx_pt", 0)), 2)
            box[1] = round(box[1] + float(op.get("dy_pt", 0)), 2)
            el["bbox_pt"] = box
        else:
            raise FixtureError(f"unknown op {op['op']!r}")
    return out


def apply_variant(pages: list[dict], variant: dict) -> list[dict]:
    """Rewriting ids/names is what PowerPoint does on re-save; the differ must cope."""
    out = copy.deepcopy(pages)
    offset = int(variant.get("id_offset") or 0)
    prefix = variant.get("name_prefix") or ""
    for page in out:
        for el in page["elements"]:
            el["shape_id"] = int(el["shape_id"]) + offset
            if prefix:
                el["name"] = f"{prefix}{el['name']}"
    return out


def build(spec: dict, out: Path, variant_name: str | None,
          template_override: str | None = None, which: str = "before") -> None:
    """``which='before'`` writes the baseline, ``'after'`` the human-edited one."""
    template = Path(template_override) if template_override else (
        SKILL / spec.get("template", "assets/templates/ppttemplate-minimal-green-16x9.pptx"))
    if not template.is_file():
        raise FixtureError(f"template not found: {template}")

    pages = spec["pages"]
    before_pages = copy.deepcopy(pages)
    after_pages = apply_ops(pages, spec.get("after") or [])
    if variant_name:
        variants = spec.get("variants") or {}
        if variant_name not in variants:
            raise FixtureError(f"spec has no variant {variant_name!r}; "
                               f"known: {sorted(variants)}")
        after_pages = apply_variant(after_pages, variants[variant_name])

    with zipfile.ZipFile(template) as zf:
        parts = {name: zf.read(name) for name in zf.namelist()}
        order = slide_parts(zf)[:len(before_pages)]
        if len(order) < len(before_pages):
            raise FixtureError(f"template {template.name} has only {len(order)} slides")
        pres_rels = rels_of(zf, "ppt/presentation.xml")
        title_layout = layout_part(zf, "title")
        blank_layout = layout_part(zf, "blank")

    rid_by_target = {r["target"].lstrip("/"): r["id"] for r in pres_rels
                     if (r["target"] or "").endswith(".xml")}
    kept_rids = [rid_by_target[part[len("ppt/"):]] if part[len("ppt/"):] in rid_by_target
                 else rid_by_target[part] for part in order]

    def drop(name: str) -> None:
        parts.pop(name, None)

    def build_slide(page: dict, part: str) -> None:
        need_image = any(e["kind"] == "picture" for e in page["elements"])
        layout = title_layout if page.get("layout") == "title" else blank_layout
        rels = [{"id": "rId1",
                 "type": f"{R}/slideLayout",
                 "target": "../" + layout.split("/", 1)[1],
                 "mode": None}]
        if need_image:
            rels.append({"id": "rId2", "type": f"{R}/image",
                         "target": "../media/fixture.png", "mode": None})
            parts["ppt/media/fixture.png"] = png_bytes()
        parts[part] = render_slide_xml(page, "rId2" if need_image else None)
        parts[_rels_part(part)] = rels_xml(rels)

    render_pages = after_pages if which == "after" else before_pages
    for page, part in zip(render_pages, order):
        build_slide(page, part)

    # presentation.xml: keep the two slide entries whose rIds survived
    pres = etree.fromstring(parts["ppt/presentation.xml"])
    lst = pres.find(f"{{{P}}}sldIdLst")
    keep_ids = set(kept_rids)
    for sid in list(lst):
        if sid.get(f"{{{R}}}id") not in keep_ids:
            lst.remove(sid)
    parts["ppt/presentation.xml"] = etree.tostring(pres, xml_declaration=True,
                                                   encoding="UTF-8", standalone=True)

    # prune: slides that are not ours, then anything no surviving rel points at
    for name in list(parts):
        if re.fullmatch(r"ppt/slides/slide\d+\.xml", name) and name not in order:
            drop(name)
            drop(_rels_part(name))

    referenced: set[str] = set()
    for name in list(parts):
        if not name.endswith(".rels"):
            continue
        owner = name.replace("_rels/", "").replace(".rels", "")
        for rel in rels_of_zip(parts[name]):
            if rel.get("mode") == "External" or not rel.get("target"):
                continue
            referenced.add(resolve_target(owner, rel["target"]))
    for name in list(parts):
        if name.startswith("ppt/media/") and name not in referenced:
            drop(name)

    # rels that point at a part we just removed
    for name in list(parts):
        if not name.endswith(".rels"):
            continue
        owner = name.replace("_rels/", "").replace(".rels", "")
        kept = [r for r in rels_of_zip(parts[name])
                if r.get("mode") == "External"
                or resolve_target(owner, r.get("target") or "") in parts]
        parts[name] = rels_xml(kept)

    # [Content_Types].xml: no overrides for parts that are gone
    types = etree.fromstring(parts["[Content_Types].xml"])
    for node in list(types):
        part_name = node.get("PartName")
        if part_name and part_name.lstrip("/") not in parts:
            types.remove(node)
    if not any(n.get("Extension", "").lower() == "png" for n in types):
        default = etree.SubElement(types, f"{{{CONTENT_TYPES}}}Default")
        default.set("Extension", "png")
        default.set("ContentType", "image/png")
    parts["[Content_Types].xml"] = etree.tostring(types, xml_declaration=True,
                                                  encoding="UTF-8", standalone=True)

    out.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zf:
        for name in sorted(parts):
            info = zipfile.ZipInfo(name, date_time=(2026, 1, 1, 0, 0, 0))
            info.compress_type = zipfile.ZIP_DEFLATED
            zf.writestr(info, parts[name])


def rels_of_zip(blob: bytes) -> list[dict]:
    root = etree.fromstring(blob)
    return [{"id": rel.get("Id"), "type": rel.get("Type"), "target": rel.get("Target"),
             "mode": rel.get("TargetMode")}
            for rel in root.iter(f"{{{PKG}}}Relationship")]


def main(argv: list[str] | None = None) -> int:
    _force_utf8_stdout()
    ap = argparse.ArgumentParser(description="Build the S6.5 diff regression decks.")
    ap.add_argument("--spec", default=str(HERE / "diff_sample.json"),
                    help="fixture spec (default: scripts/diff_sample.json)")
    ap.add_argument("--out-dir", required=True, help="where before/after .pptx go")
    ap.add_argument("--variant", help="extra after-variant: renumbered / renamed / ...")
    ap.add_argument("--template", help="override the template deck to rewrite")
    ap.add_argument("--quiet", action="store_true")
    args = ap.parse_args(argv)

    spec_path = Path(args.spec)
    try:
        spec = json.loads(spec_path.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError) as exc:
        print(f"ERROR: cannot read spec {spec_path}: {exc}", file=sys.stderr)
        return 2
    if not isinstance(spec.get("pages"), list) or len(spec["pages"]) < 2:
        print(f"ERROR: spec needs at least two pages", file=sys.stderr)
        return 2

    out_dir = Path(args.out_dir)
    before = out_dir / "before.pptx"
    after = out_dir / ("after.pptx" if not args.variant else f"after_{args.variant}.pptx")
    try:
        with tempfile.TemporaryDirectory() as tmp:      # build then move: no half decks
            tmp_before = Path(tmp) / "before.pptx"
            tmp_after = Path(tmp) / "after.pptx"
            build(spec, tmp_before, None, args.template, "before")
            build(spec, tmp_after, args.variant, args.template, "after")
            out_dir.mkdir(parents=True, exist_ok=True)
            before.write_bytes(tmp_before.read_bytes())
            after.write_bytes(tmp_after.read_bytes())
    except (FixtureError, KeyError, etree.XMLSyntaxError, zipfile.BadZipFile) as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 2

    if not args.quiet:
        print(f"fixture: {before} ({before.stat().st_size} B), "
              f"{after} ({after.stat().st_size} B)")
        for op in spec.get("after") or []:
            print(f"  after 变更：{op['op']} · 第 {op['page']} 页 · {op['name']}")
        if args.variant:
            print(f"  variant：{args.variant} — "
                  f"{(spec.get('variants') or {}).get(args.variant, {}).get('why', '')}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
