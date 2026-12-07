#!/usr/bin/env python
"""Dump every slide's text to markdown for the S8 language-polish pass.

Polish works better on flat text than on a binary deck: the reviewer sees all
wording in one place, and the diff is reviewable before anything is written
back. This script produces that flat text plus a speaker-notes section.

Usage
-----
    python dump_text.py deck.pptx
    python dump_text.py deck.pptx -o work/text-dump.md --notes --tables

Layout mirrors the deck::

    ## 物理页 3  (slide3.xml)
    ### 标题
    ...
    ---
    [备注] 这一页强调 ...

Exit codes: 0 ok, 2 cannot read.
"""
from __future__ import annotations

import argparse
import sys
import zipfile
from pathlib import Path

from lxml import etree

NS = {
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
}


def _force_utf8_stdout() -> None:
    for stream in (sys.stdout, sys.stderr):
        enc = (getattr(stream, "encoding", "") or "").lower().replace("-", "")
        if enc != "utf8":
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")  # type: ignore[union-attr]
            except (AttributeError, ValueError):
                pass


def slide_order(zf: zipfile.ZipFile) -> list[str]:
    """Return slide parts in presentation order (not filename order)."""
    pres = etree.fromstring(zf.read("ppt/presentation.xml"))
    rels = etree.fromstring(zf.read("ppt/_rels/presentation.xml.rels"))
    rid_to_target = {
        r.get("Id"): r.get("Target", "")
        for r in rels.findall("{http://schemas.openxmlformats.org/package/2006/relationships}Relationship")
    }
    order: list[str] = []
    lst = pres.find("p:sldIdLst", NS)
    if lst is None:
        return sorted(n for n in zf.namelist()
                      if n.startswith("ppt/slides/slide") and n.endswith(".xml"))
    for sld_id in lst:
        rid = sld_id.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id")
        target = rid_to_target.get(rid, "")
        if not target:
            continue
        part = "ppt/" + target.lstrip("/").replace("ppt/", "", 1) if target.startswith("slides/") else target
        part = part.replace("ppt/ppt/", "ppt/")
        if part.startswith("../"):
            part = part[3:]
        if not part.startswith("ppt/"):
            part = "ppt/" + part
        if part in zf.namelist():
            order.append(part)
    return order or sorted(n for n in zf.namelist()
                           if n.startswith("ppt/slides/slide") and n.endswith(".xml"))


def shape_text(shape) -> list[str]:
    """Paragraph-level text of one shape, preserving paragraph breaks."""
    out: list[str] = []
    for para in shape.iter(f"{{{NS['a']}}}p"):
        buf: list[str] = []
        for node in para:
            local = etree.QName(node).localname
            if local in ("r", "fld"):
                t = node.find("a:t", NS)
                if t is not None and t.text:
                    buf.append(t.text)
            elif local == "br":
                buf.append("\n")
        line = "".join(buf).strip()
        if line:
            out.append(line)
    return out


def table_rows(shape) -> list[list[str]]:
    rows: list[list[str]] = []
    for tr in shape.iter(f"{{{NS['a']}}}tr"):
        cells = []
        for tc in tr.findall(f"{{{NS['a']}}}tc"):
            cells.append(" ".join(shape_text(tc)).strip())
        if any(cells):
            rows.append(cells)
    return rows


def notes_text(zf: zipfile.ZipFile, slide_part: str) -> str:
    rels_path = slide_part.replace("slides/", "slides/_rels/") + ".rels"
    try:
        rels = etree.fromstring(zf.read(rels_path))
    except KeyError:
        return ""
    for rel in rels:
        if rel.get("Type", "").endswith("/notesSlide"):
            target = rel.get("Target", "").replace("../", "")
            part = "ppt/" + target if not target.startswith("ppt/") else target
            try:
                root = etree.fromstring(zf.read(part))
            except KeyError:
                return ""
            lines = []
            for sp in root.iter(f"{{{NS['p']}}}sp"):
                ph = sp.find(".//p:ph", NS)
                if ph is not None and ph.get("type") == "body":
                    lines.extend(shape_text(sp))
            return "\n".join(lines).strip()
    return ""


def dump(path: Path, want_notes: bool, want_tables: bool) -> str:
    with zipfile.ZipFile(path) as zf:
        parts = slide_order(zf)
        chunks: list[str] = [f"# 文字导出：{path.name}\n",
                             f"共 {len(parts)} 张物理页\n"]
        for i, part in enumerate(parts, 1):
            root = etree.fromstring(zf.read(part))
            chunks.append(f"\n## 物理页 {i}  ({Path(part).name})\n")
            shapes = root.find("p:cSld/p:spTree", NS)
            if shapes is None:
                continue
            for sp in shapes.iter(f"{{{NS['p']}}}sp"):
                lines = shape_text(sp)
                if lines:
                    chunks.extend(f"- {ln}" for ln in lines)
                if want_tables:
                    for row in table_rows(sp):
                        chunks.append("  | " + " | ".join(row) + " |")
            if want_notes:
                note = notes_text(zf, part)
                if note:
                    chunks.append(f"\n> [备注] {note.replace(chr(10), ' / ')}\n")
            chunks.append("\n---")
        return "\n".join(chunks)


def main(argv: list[str] | None = None) -> int:
    _force_utf8_stdout()
    ap = argparse.ArgumentParser(description="Dump deck text for language polish.")
    ap.add_argument("deck")
    ap.add_argument("-o", "--output", help="write markdown here (default: stdout)")
    ap.add_argument("--notes", action="store_true", help="include speaker notes")
    ap.add_argument("--tables", action="store_true", help="include table cells")
    args = ap.parse_args(argv)

    path = Path(args.deck)
    if not path.is_file():
        print(f"ERROR: {path} not found", file=sys.stderr)
        return 2
    try:
        text = dump(path, args.notes, args.tables)
    except (zipfile.BadZipFile, KeyError) as exc:
        print(f"ERROR: not a readable .pptx: {exc}", file=sys.stderr)
        return 2

    if args.output:
        out = Path(args.output)
        out.parent.mkdir(parents=True, exist_ok=True)
        out.write_text(text, encoding="utf-8")
        print(f"written: {out}  ({len(text)} chars)")
    else:
        print(text)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
