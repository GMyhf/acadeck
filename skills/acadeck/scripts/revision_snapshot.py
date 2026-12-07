"""Read saved PowerPoint objects and referenced assets for revision checks.

This module only reads OOXML. PowerPoint owns all document writes.
"""
from __future__ import annotations

from difflib import SequenceMatcher
import hashlib
import posixpath
import re
from dataclasses import asdict, dataclass
from functools import cache
from pathlib import Path
from urllib.parse import unquote
from zipfile import ZipFile

from lxml import etree

from snapshot_deck import A, EMU_PT, P, PKG, R, SHAPE_TAGS, shape_bbox

NS = {"a": A, "p": P, "r": R}
FOOTER = re.compile(r"(?:^|[-_])(?:pagenum|page-number)(?:-|$)", re.I)
KEY = "ACADECK_KEY"
GROUP = "ACADECK_GROUP"
ROLE = "ACADECK_ROLE"
ROLES = {"CONTENT", "COVER", "DIVIDER", "UNNUMBERED", "APPENDIX"}
FIELDS = ("left", "top", "width", "height")


def digest(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def local(node) -> str:
    return etree.QName(node).localname


def styled_text(el, style_signature=None) -> list[tuple[str, str]]:
    text = []
    for i, para in enumerate(el.findall(f"{{{A}}}p")):
        if i:
            text.append(("\n", ""))
        for run in para:
            if run.tag == f"{{{A}}}br":
                text.append(("\v", ""))
            else:
                raw = "".join(t.text or "" for t in run.iter(f"{{{A}}}t"))
                if raw:
                    text.append((raw, style_signature(run.find(f"{{{A}}}rPr")) if style_signature else ""))
    return text


def empty_style(node) -> bool:
    return node.tag in (f"{{{A}}}pPr", f"{{{A}}}rPr") and not node.attrib and not len(node) and not node.text


def plain_text(el) -> str:
    return "".join(value for value, _ in styled_text(el))


def styles_preserved(before, after) -> bool:
    old = [style for text, style in before.runs for _ in text]
    new = [style for text, style in after.runs for _ in text]
    matches = SequenceMatcher(None, before.text, after.text, autojunk=False).get_matching_blocks()
    return all(old[i:i+n] == new[j:j+n] for i, j, n in matches)


@dataclass
class Shape:
    id: int
    name: str
    kind: str
    bbox: list[float] | None
    text: str | None
    picture: str | None
    picture_part: str | None
    can_replace_picture: bool
    formulas: int
    runs: list[tuple[str, str]]
    signature: str
    without_geometry: str
    without_text_and_geometry: str

    @property
    def is_footer(self) -> bool:
        return bool(FOOTER.search(self.name))


@dataclass
class Slide:
    id: int
    index: int
    title: str
    section: str
    hidden: bool
    divider: bool
    notes: str
    other_notes: str
    tags: dict[str, str]
    shapes: list[Shape]
    fixed: str
    animation: str
    transition: str

    @property
    def footers(self) -> list[Shape]:
        return [sh for sh in self.shapes if sh.is_footer]


class Package:
    def __init__(self, archive: ZipFile) -> None:
        self.zip = archive
        self.members = set(archive.namelist())
        self.part_ids: dict[str, int] = {}

    @cache
    def xml(self, part: str):
        return etree.fromstring(self.zip.read(part))

    @cache
    def relationships(self, part: str) -> dict[str, tuple[str, str, bool]]:
        folder, name = posixpath.split(part)
        path = posixpath.join(folder, "_rels", name + ".rels")
        if path not in self.members:
            return {}
        result = {}
        for node in self.xml(path).iter(f"{{{PKG}}}Relationship"):
            target = unquote(node.get("Target"))
            external = node.get("TargetMode") == "External"
            if not external:
                target = (target.lstrip("/") if target.startswith("/") else
                          posixpath.normpath(posixpath.join(folder, target)))
            result[node.get("Id")] = node.get("Type"), target, external
        return result

    def node_hash(self, node, part: str, *, omit: frozenset[str] = frozenset(),
                  chain: tuple[str, ...] = ()) -> str:
        if node is None or empty_style(node):
            return ""
        rels = self.relationships(part)

        def walk(el):
            args = []
            for name, val in el.attrib.items():
                if name.startswith(f"{{{R}}}") and val in rels:
                    rel_type, target, external = rels[val]
                    val = self.target(rel_type, target, external, chain)
                args.append((name, val))
            children = [walk(child) for child in el if isinstance(child.tag, str)
                        and local(child) not in omit
                        and local(child) not in {"creationId", "modId"} and not empty_style(child)]
            return el.tag, tuple(sorted(args)), el.text or "", children

        return digest(repr(walk(node)).encode("utf-8"))

    @cache
    def target(self, rel_type: str, part: str, external: bool,
               chain: tuple[str, ...]) -> str:
        if external:
            return f"{rel_type}:{part}"
        if part in self.part_ids:
            return f"slide:{self.part_ids[part]}"
        if part not in self.members:
            return f"missing:{part}"
        if part in chain:
            return "relationship-cycle"
        if not part.endswith(".xml"):
            return digest(self.zip.read(part))
        return self.node_hash(self.xml(part), part, chain=(*chain, part))

    def slide_order(self) -> list[tuple[int, str]]:
        part = "ppt/presentation.xml"
        refs = self.relationships(part)
        order = [(int(el.get("id")), refs[el.get(f"{{{R}}}id")][1])
                 for el in self.xml(part).findall(f"{{{P}}}sldIdLst/{{{P}}}sldId")]
        self.part_ids = {target: sid for sid, target in order}
        return order

    def slide(self, sid: int, index: int, part: str) -> Slide:
        root = self.xml(part)
        refs = self.relationships(part)
        title, section = "", ""
        divider = False
        shapes = []
        animation = root.find(f"{{{P}}}timing")
        animation_ids = {int(el.get("spid")) for el in root.iter(f"{{{P}}}spTgt")
                         if (el.get("spid") or "").isdigit()}
        shape_tree = root.find(f".//{{{P}}}spTree")
        for item in shape_tree:
            if item.tag not in SHAPE_TAGS and local(item) != 'AlternateContent':
                continue
            props = item.find(f".//{{{P}}}cNvPr")
            number, name = int(props.get("id")), props.get("name")
            tx = item.find(f"{{{P}}}txBody")
            runs = styled_text(tx, lambda n: self.node_hash(n, part)) if tx is not None else []
            text = "".join(value for value, _ in runs) if tx is not None else None
            ph = item.find(f".//{{{P}}}ph")
            if text and (name.endswith("-title") or ph is not None
                         and ph.get("type") in ("title", "ctrTitle")):
                title = title or text
            if name in ("!!页眉章节", "acadeck-section"):
                section = text or ""
            if name == "章节过场-title":
                divider = True
            blip = item.find(f"{{{P}}}blipFill/{{{A}}}blip")
            file, picture = None, None
            if blip is not None and blip.get(f"{{{R}}}embed") in refs:
                _, file, ext = refs[blip.get(f"{{{R}}}embed")]
                if not ext and file in self.members:
                    picture = digest(self.zip.read(file))
            crop = item.find(f".//{{{A}}}srcRect")
            sppr = item.find(f"{{{P}}}spPr")
            complex_picture = (
                any(int(crop.get(k, "0")) for k in ("l", "t", "r", "b")) if crop is not None else False
            )
            # Preserve connectors and actions elsewhere that refer to the old shape id.
            connected = any((local(el) in {"stCxn", "endCxn"} and el.get("id") == str(number))
                            for el in root.iter())
            formulas = sum(1 for n in item.iter()
                           if isinstance(n.tag, str) and local(n) == "oMath")
            shapes.append(Shape(
                number, name, local(item), shape_bbox(item), text, picture, file,
                bool(picture and item.tag == f"{{{P}}}pic"
                     and all(local(child) == "extLst" for child in blip)
                     and number not in animation_ids
                     and not connected and not complex_picture
                     and all(local(child) == "extLst" for child in props) and sppr is not None
                     and all(local(child) in {"xfrm", "prstGeom"} for child in sppr)
                     and len(item.findall(f"{{{P}}}style")) == 0
                     and item.find(f".//{{{P}}}extLst") is None),
                formulas, runs, self.node_hash(item, part),
                self.node_hash(item, part, omit=frozenset({"xfrm"})),
                self.node_hash(item, part, omit=frozenset({"xfrm", "txBody"})),
            ))
        note, other_notes = "", ""
        tags = {}
        for typ, target, external in refs.values():
            if external:
                continue
            if typ.endswith("/notesSlide"):
                tree = self.xml(target)
                items = tree.xpath("//p:sp[p:nvSpPr/p:nvPr/p:ph[@type='body']]", namespaces=NS)
                if items:
                    text = items[0].find(f"{{{P}}}txBody")
                    note = plain_text(text) if text is not None else ""
                    if text is not None:
                        items[0].remove(text)
                # PowerPoint updates the automatic physical slide number in notes when inserting slides.
                for num in tree.xpath("//a:fld[@type='slidenum']/a:t", namespaces=NS):
                    num.text = ""
                other_notes = self.node_hash(tree, target)
            if typ.endswith("/tags"):
                tags = {n.get("name"): n.get("val") for n in self.xml(target).iter(f"{{{P}}}tag")}
        # Only ordering, the explicitly managed tags, requested shapes and notes may change.
        omitted = frozenset({"spTree", "custDataLst", "timing", "transition"})
        extensions = [el for el in root if local(el) == "AlternateContent"]
        fixed_root = etree.fromstring(etree.tostring(root))
        fixed_root.attrib.pop("show", None)
        return Slide(sid, index, title, section, root.get("show") == "0", divider, note,
                     other_notes, tags, shapes,
                     self.node_hash(fixed_root, part, omit=omitted | {"AlternateContent"}),
                     self.node_hash(animation, part),
                     self.node_hash(root.find(f"{{{P}}}transition"), part) +
                     "".join(self.node_hash(el, part) for el in extensions))


def scan(path: Path, *, check_package: bool = False) -> list[Slide]:
    with ZipFile(path) as archive:
        if check_package and (bad := archive.testzip()) is not None:
            raise ValueError(f"保存后的 PPTX 部件损坏：{bad}")
        package = Package(archive)
        try:
            return [package.slide(sid, index, part)
                    for index, (sid, part) in enumerate(package.slide_order(), 1)]
        finally:
            package.xml.cache_clear()
            package.relationships.cache_clear()
            package.target.cache_clear()


def describe(slides: list[Slide]) -> list[dict]:
    return [asdict(s) for s in slides]


def lookup_shape(slide: Slide, ref: int | str) -> Shape:
    matches = [sh for sh in slide.shapes if
               sh.id == ref or isinstance(ref, str) and sh.name == ref]
    if len(matches) != 1:
        raise ValueError(f"第 {slide.index} 张（ID {slide.id}）对象 {ref!r} 必须唯一存在，找到 {len(matches)} 个")
    return matches[0]
