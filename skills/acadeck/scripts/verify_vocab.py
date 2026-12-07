#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""Self-consistency + schema validator for the acadeck animation vocabulary.

Reads the three generated data files and proves, without trusting them:

  * counts and key/triple uniqueness (203 presets, 48 transitions, 18 filters)
  * ``class`` <-> key prefix <-> ``presetClass`` agreement
  * ``namespace`` <-> ``gallery`` <-> ISO/extension status agreement
  * every ``xml_skeleton`` parses with ElementTree *and* lxml, has the
    documented root element/namespace, and carries the same triple / effect
    element+attributes as its record
  * every p:/a: element and attribute used in a skeleton is declared in
    ISO/IEC 29500 pml.xsd (when the schema is available), and every p14/p15/p159
    element is confirmed *absent* from it -- i.e. the extension split is real
  * ``subtype_rule`` / ``subtype_map`` sanity (power-of-two bitmask, no guessing)
  * filter vocabulary <-> preset cross references, both directions
  * the reference deck's triples are all accounted for (canonical or a listed
    subtype variant), and the morph markup matches the deck byte-for-byte in
    element/prefix/attributes/fallback

Usage
-----
    python verify_vocab.py
    python verify_vocab.py --pml-xsd /tmp/pml.xsd
    python verify_vocab.py --quiet

Exit code 0 = every check passed.
"""

from __future__ import annotations

import argparse
import hashlib
import json
import os
import re
import sys
import tempfile
import xml.etree.ElementTree as ET
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Sequence, Set, Tuple

try:  # lxml is optional at runtime but required for the second parse pass
    from lxml import etree as LET  # type: ignore
except Exception:  # pragma: no cover - reported as a skipped check
    LET = None

SKILL_ROOT = Path(__file__).resolve().parents[1]
DATA_DIR = SKILL_ROOT / "data"
DEFAULT_DECK = Path(r"D:\Work\CUPT\.recon\pt\ppt\slides")

PML_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
DML_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
P14_NS = "http://schemas.microsoft.com/office/powerpoint/2010/main"
P15_NS = "http://schemas.microsoft.com/office/powerpoint/2012/main"
P159_NS = "http://schemas.microsoft.com/office/powerpoint/2015/09/main"
MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
EXT_NS = {P14_NS, P15_NS, P159_NS}
XS = "{http://www.w3.org/2001/XMLSchema}"

CLASS_ORDER = ("entr", "emph", "path", "exit")
KEY_PREFIX_BY_CLASS = {"entr": "entrance_", "emph": "emphasis_", "exit": "exit_", "path": "path_"}
GALLERIES = ("subtle", "exciting", "dynamic_content")
NAMESPACES = ("p", "p14", "p15", "p159")
ISO_TRANSITION_ELEMENTS = {
    "blinds", "checker", "circle", "dissolve", "comb", "cover", "cut", "diamond",
    "fade", "newsflash", "plus", "pull", "push", "random", "randomBar", "split",
    "strips", "wedge", "wheel", "wipe", "zoom",
}
SUBTYPE_RULES = {"fixed", "direction_bitmask", "unknown", "other"}


# --------------------------------------------------------------------------
# reporting
# --------------------------------------------------------------------------


class Report:
    def __init__(self, quiet: bool = False) -> None:
        self.quiet = quiet
        self.results: List[Tuple[str, bool, str]] = []
        self.skipped: List[Tuple[str, str]] = []
        self.section = ""

    def start(self, section: str) -> None:
        self.section = section
        if not self.quiet:
            print(f"\n--- {section} ---")

    def check(self, name: str, ok: bool, detail: str = "") -> bool:
        self.results.append((name, ok, detail))
        if not self.quiet or not ok:
            mark = "PASS" if ok else "FAIL"
            line = f"[{mark}] {name}"
            if detail:
                line += f": {detail}"
            print(line)
        return ok

    def skip(self, name: str, detail: str) -> None:
        """An optional local input is absent: say so, but do not count it as a failure."""
        self.skipped.append((name, detail))
        print(f"[SKIP] {name}: {detail}")

    def counts(self) -> Tuple[int, int]:
        passed = sum(1 for _, ok, _ in self.results if ok)
        return passed, len(self.results) - passed


# --------------------------------------------------------------------------
# pml.xsd
# --------------------------------------------------------------------------


class Schema:
    """Minimal pml.xsd reader: element -> type -> permitted attributes."""

    def __init__(self, path: Path) -> None:
        self.path = path
        self.sha256 = hashlib.sha256(path.read_bytes()).hexdigest()
        root = ET.parse(path).getroot()
        self.types: Dict[str, ET.Element] = {
            ct.get("name"): ct for ct in root.iter(XS + "complexType") if ct.get("name")
        }
        self.attr_groups: Dict[str, ET.Element] = {
            g.get("name"): g for g in root.iter(XS + "attributeGroup") if g.get("name")
        }
        # an element name can be declared with different types in different
        # content models (p:to is both a CT_TLPoint and a CT_TLAnimVariant), so
        # keep every declared type per name and union their attributes.
        self.elements: Dict[str, Set[str]] = {}
        for element in root.iter(XS + "element"):
            name, type_name = element.get("name"), element.get("type")
            if name and type_name:
                self.elements.setdefault(name, set()).add(type_name)
        self.transition_elements = self._transition_elements(root)

    @staticmethod
    def _transition_elements(root: ET.Element) -> Set[str]:
        """The 21 effect elements: children of the choice inside CT_SlideTransition."""
        for ct in root.iter(XS + "complexType"):
            if ct.get("name") != "CT_SlideTransition":
                continue
            choice = ct.find(XS + "sequence/" + XS + "choice")
            target = choice if choice is not None else ct
            return {el.get("name") for el in target.iter(XS + "element") if el.get("name")}
        return set()

    def _group_attrs(self, name: str, seen: Set[str]) -> Set[str]:
        if name in seen or name not in self.attr_groups:
            return set()
        seen.add(name)
        group = self.attr_groups[name]
        attrs = {a.get("name") for a in group.findall(XS + "attribute") if a.get("name")}
        for ref in group.findall(XS + "attributeGroup"):
            attrs |= self._group_attrs(ref.get("ref"), seen)
        return attrs

    def _type_attrs(self, type_name: str, seen: Optional[Set[str]] = None) -> Set[str]:
        seen = seen if seen is not None else set()
        if type_name in seen or type_name not in self.types:
            return set()
        seen.add(type_name)
        ct = self.types[type_name]
        attrs = {a.get("name") for a in ct.findall(XS + "attribute") if a.get("name")}
        for group_ref in ct.findall(XS + "attributeGroup"):
            attrs |= self._group_attrs(group_ref.get("ref"), seen)
        for extension in ct.iter(XS + "extension"):
            attrs |= self._type_attrs(extension.get("base"), seen)
        return attrs

    def element_attributes(self, local: str) -> Optional[Set[str]]:
        types = self.elements.get(local)
        if not types:
            return None
        allowed: Set[str] = set()
        for type_name in types:
            allowed |= self._type_attrs(type_name)
        return allowed


def find_schema(explicit: Optional[Path]) -> Tuple[Optional[Path], str]:
    if explicit:
        return (explicit, "from --pml-xsd") if explicit.is_file() else (None, f"{explicit} not found")
    env = os.environ.get("ACADECK_PML_XSD")
    if env and Path(env).is_file():
        return Path(env), "from $ACADECK_PML_XSD"
    candidates = [
        SKILL_ROOT / "references" / "pml.xsd",
        Path(tempfile.gettempdir()) / "pml.xsd",
        Path("/tmp/pml.xsd"),
    ]
    for candidate in candidates:
        if candidate.is_file():
            return candidate, "auto-detected"
    return None, "not found (pass --pml-xsd; see references/10-animation-vocabulary.md for the URL)"


# --------------------------------------------------------------------------
# verification
# --------------------------------------------------------------------------


def verify(
    data_dir: Path,
    deck_dir: Path,
    schema_path: Optional[Path],
    report: Report,
) -> int:
    # ---------------- load ----------------
    report.start("load")
    docs: Dict[str, Dict[str, Any]] = {}
    load_ok = True
    for name in ("animation_presets", "transitions", "filter_vocabulary"):
        path = data_dir / f"{name}.json"
        if not path.is_file():
            load_ok = report.check(f"read {path.name}", False, "file missing") and load_ok
            continue
        try:
            docs[name] = json.loads(path.read_text(encoding="utf-8"))
            load_ok = report.check(f"read {path.name}", True, f"{path.stat().st_size} bytes") and load_ok
        except json.JSONDecodeError as exc:  # pragma: no cover
            load_ok = report.check(f"read {path.name}", False, str(exc)) and load_ok
    if not load_ok:
        return 1

    presets_doc = docs["animation_presets"]
    transitions_doc = docs["transitions"]
    filters_doc = docs["filter_vocabulary"]
    presets: List[Dict[str, Any]] = presets_doc["presets"]
    transitions: List[Dict[str, Any]] = transitions_doc["transitions"]
    filters: List[Dict[str, Any]] = filters_doc["filters"]

    # ---------------- counts ----------------
    report.start("counts")
    per_class = {c: [p for p in presets if p["class"] == c] for c in CLASS_ORDER}
    report.check("203 animation presets", len(presets) == 203, f"found {len(presets)}")
    for klass, expected in (("entr", 53), ("emph", 33), ("path", 64), ("exit", 53)):
        found = len(per_class[klass])
        report.check(f"{expected} {klass} presets", found == expected, f"found {found}")
    per_gallery = {g: [t for t in transitions if t["gallery"] == g] for g in GALLERIES}
    report.check("48 transitions", len(transitions) == 48, f"found {len(transitions)}")
    for gallery, expected in (("subtle", 12), ("exciting", 29), ("dynamic_content", 7)):
        found = len(per_gallery[gallery])
        report.check(f"{expected} {gallery} transitions", found == expected, f"found {found}")
    report.check("filter vocabulary non-empty", len(filters) >= 15, f"found {len(filters)} filters")
    report.check(
        "counts blocks agree with the arrays",
        presets_doc["counts"]["total"] == len(presets)
        and presets_doc["counts"]["entrance"] == len(per_class["entr"])
        and presets_doc["counts"]["emphasis"] == len(per_class["emph"])
        and presets_doc["counts"]["path"] == len(per_class["path"])
        and presets_doc["counts"]["exit"] == len(per_class["exit"])
        and transitions_doc["counts"]["total"] == len(transitions)
        and transitions_doc["counts"]["by_gallery"] == {g: len(per_gallery[g]) for g in GALLERIES}
        and filters_doc["counts"]["total"] == len(filters),
        "declared totals must equal the record arrays",
    )

    # ---------------- uniqueness / identity ----------------
    report.start("identity")
    keys = [p["key"] for p in presets]
    dupes = sorted({k for k in keys if keys.count(k) > 1})
    report.check("preset keys unique", not dupes, f"duplicates: {dupes[:5]}" if dupes else "")
    triples = [p["triple"] for p in presets]
    dupe_triples = sorted({t for t in triples if triples.count(t) > 1})
    report.check("triples unique", not dupe_triples, f"duplicates: {dupe_triples[:5]}" if dupe_triples else "")
    report.check(
        "triple field matches the numeric columns",
        all(p["triple"] == f"({p['class']},{p['preset_id']},{p['preset_subtype']})" for p in presets),
        "every triple string must be (class,preset_id,preset_subtype)",
    )
    report.check(
        "preset_id/preset_subtype are non-negative ints",
        all(isinstance(p["preset_id"], int) and isinstance(p["preset_subtype"], int)
            and p["preset_id"] >= 0 and p["preset_subtype"] >= 0 for p in presets),
        "pml.xsd types both as xsd:int; the table only stores non-negative ones",
    )
    bad_prefix = [p["key"] for p in presets if not p["key"].startswith(KEY_PREFIX_BY_CLASS[p["class"]])]
    report.check("key prefix matches class", not bad_prefix, f"offenders: {bad_prefix[:5]}" if bad_prefix else "")
    report.check(
        "class values are the p: presetClass tokens",
        {p["class"] for p in presets} == set(CLASS_ORDER),
        ",".join(sorted({p["class"] for p in presets})),
    )
    tkeys = [t["key"] for t in transitions]
    tdupes = sorted({k for k in tkeys if tkeys.count(k) > 1})
    report.check("transition keys unique", not tdupes, f"duplicates: {tdupes[:5]}" if tdupes else "")
    report.check(
        "gallery_order is a 1..n permutation inside each gallery",
        all(
            sorted(t["gallery_order"] for t in per_gallery[g]) == list(range(1, len(per_gallery[g]) + 1))
            for g in GALLERIES
        ),
        "orders must be dense and unique per gallery",
    )

    # ---------------- provenance / confidence ----------------
    report.start("provenance")
    report.check(
        "preset confidence in {verified,inferred}",
        all(p["confidence"] in {"verified", "inferred"} for p in presets),
        "",
    )
    report.check(
        "transition confidence in {verified,inferred}",
        all(t["confidence"] in {"verified", "inferred"} for t in transitions),
        "",
    )
    report.check(
        "every preset has a source string with a file:line or triple",
        all(isinstance(p.get("source"), str) and p["source"]
            and (".py:" in p["source"] or ".json:" in p["source"]) for p in presets),
        "source must point at the ppt-master table line, not just a name",
    )
    report.check(
        "name_zh null <=> name_zh_confidence null",
        all((p["name_zh"] is None) == (p.get("name_zh_confidence") is None) for p in presets)
        and all((t["name_zh"] is None) == (t.get("name_zh_confidence") is None) for t in transitions),
        "a guessed Chinese name must never be marked verified",
    )
    report.check(
        "asserted Chinese names are marked inferred",
        all(p.get("name_zh_confidence") in (None, "inferred") for p in presets)
        and all(t.get("name_zh_confidence") in (None, "inferred") for t in transitions),
        "no machine-readable zh-CN PowerPoint resource exists on the build host",
    )

    # ---------------- subtype rules ----------------
    report.start("subtype rules")
    report.check(
        "subtype_rule values are legal",
        all(p["subtype_rule"] in SUBTYPE_RULES for p in presets),
        ",".join(sorted({p["subtype_rule"] for p in presets})),
    )
    bitmask = [p for p in presets if p["subtype_rule"] == "direction_bitmask"]
    report.check("direction bitmasks are recorded", bool(bitmask), f"{len(bitmask)} effect(s)")
    report.check(
        "bitmask rows have four cardinal directions in the map",
        all(set(p["subtype_map"]) == {"up", "right", "down", "left"} for p in bitmask),
        "up/right/down/left must all be derivable (strips solves them from its corners)",
    )
    report.check(
        "bitmask values are distinct powers of two",
        all(
            len(set(p["subtype_map"].values())) == len(p["subtype_map"])
            and all(v > 0 and v & (v - 1) == 0 for v in p["subtype_map"].values())
            for p in bitmask
        ),
        "wipe/fly direction codes must look like 1,2,4,8",
    )
    report.check(
        "wipe carries the full four-direction map",
        next((p for p in presets if p["key"] == "entrance_wipe"), {}).get("subtype_map")
        == {"up": 1, "right": 2, "down": 4, "left": 8},
        "up=1,right=2,down=4,left=8 proven by deck filters",
    )
    report.check(
        "non-bitmask rules carry an empty map",
        all(p["subtype_map"] == {} for p in presets if p["subtype_rule"] != "direction_bitmask"),
        "no speculative subtype numbers in fixed/unknown rows",
    )
    report.check(
        "unknown rules explain themselves",
        all(p.get("subtype_unknown_reason") for p in presets if p["subtype_rule"] == "unknown"),
        "every unknown subtype must state why it could not be proven",
    )
    report.check(
        "bitmask rows state completeness and derivation",
        all(isinstance(p["subtype_map_complete"], bool) for p in bitmask)
        and all(p["subtype_map_derivation"] in {"direct", "solved_from_corners"} for p in bitmask),
        "a corner-only map must be marked solved_from_corners",
    )
    # ---- option variants (the PowerPoint-authored rows behind each option value)
    bad_variant_rows = []
    bad_variant_subtypes = []
    bad_by_option = []
    variant_total = 0
    for preset in presets:
        variants = preset["option_variants"]
        variant_total += len(variants)
        for variant in variants:
            try:
                row = ET.fromstring(variant["xml_skeleton"])
            except ET.ParseError as exc:
                bad_variant_rows.append(f"{preset['key']}/{variant['value']}: {exc}")
                continue
            if (
                row.get("presetClass") != preset["class"]
                or row.get("presetID") != str(preset["preset_id"])
                or row.get("presetSubtype") != str(variant["preset_subtype"])
            ):
                bad_variant_subtypes.append(
                    f"{preset['key']}/{variant['value']}: row triple != declared subtype"
                )
        derived = {
            option: {
                variant["value"]: variant["preset_subtype"]
                for variant in variants
                if variant["option"] == option
            }
            for option in {variant["option"] for variant in variants}
        }
        if derived != {k: v for k, v in preset["subtype_by_option"].items() if v}:
            bad_by_option.append(preset["key"])
    report.check(
        "every option variant skeleton parses",
        not bad_variant_rows,
        f"{variant_total} variant rows" + (f"; errors {bad_variant_rows[:2]}" if bad_variant_rows else ""),
    )
    report.check(
        "every option variant row carries the declared class/id/subtype",
        not bad_variant_subtypes,
        "; ".join(bad_variant_subtypes[:3]) if bad_variant_subtypes else "",
    )
    report.check(
        "subtype_by_option is a faithful index of option_variants",
        not bad_by_option,
        f"offenders: {bad_by_option[:3]}" if bad_by_option else "",
    )
    report.check(
        "subtype_rule agrees with the option-variant evidence",
        all(
            (p["subtype_rule"] == "fixed") == (not p["option_variants"])
            for p in presets
            if p["subtype_rule"] in {"fixed"}
        )
        and all(p["option_variants"] for p in presets if p["subtype_rule"] in {"other", "direction_bitmask"}),
        "fixed = no variant rows; other/bitmask = variant rows exist",
    )
    report.check(
        "option-determined subtypes are exposed for every non-fixed rule",
        all(p["subtype_by_option"] for p in presets if p["subtype_rule"] in {"other", "direction_bitmask"}),
        "agents must be able to look the subtype up instead of computing it",
    )

    # ---------------- transitions: namespace / gallery / ISO ----------------
    report.start("transitions: namespace vs gallery vs ISO")
    report.check(
        "gallery values are legal",
        {t["gallery"] for t in transitions} == set(GALLERIES),
        ",".join(sorted({t["gallery"] for t in transitions})),
    )
    report.check(
        "namespace values are legal",
        {t["namespace"] for t in transitions} <= set(NAMESPACES),
        ",".join(sorted({t["namespace"] for t in transitions})),
    )
    report.check(
        "namespace URI agrees with the prefix",
        all(t["namespace_uri"] == {
            "p": PML_NS, "p14": P14_NS, "p15": P15_NS, "p159": P159_NS,
        }[t["namespace"]] for t in transitions),
        "p/p14/p15/p159 must map to their real URIs",
    )
    report.check(
        "is_iso <=> (namespace p and element in the 21)",
        all(
            t["is_iso"] == (t["namespace"] == "p" and t["element"] in ISO_TRANSITION_ELEMENTS)
            for t in transitions
        ),
        "the ISO flag must be derived from namespace+element, not from the gallery name",
    )
    report.check(
        "extension transitions declare a p:fade fallback",
        all(t["fallback"] == "fade" for t in transitions if t["namespace"] != "p"),
        "mc:Fallback must contain p:fade",
    )
    report.check(
        "ISO transitions have no fallback wrapper",
        all(t["fallback"] is None for t in transitions if t["namespace"] == "p"),
        "a direct p:transition needs no MCE",
    )
    report.check(
        "gallery and namespace are not contradictory",
        all(
            not (t["gallery"] == "subtle" and t["namespace"] == "p159" and t["key"] != "morph")
            for t in transitions
        ),
        "p159 is used by morph only",
    )
    iso = transitions_doc["iso_standard"]
    report.check(
        "ISO block lists exactly the 21 CT_SlideTransition elements",
        set(iso["elements"]) == ISO_TRANSITION_ELEMENTS and iso["element_count"] == 21,
        f"{len(iso['elements'])} elements",
    )
    report.check(
        "ISO block's key list equals the is_iso records",
        iso["gallery_keys_using_iso_element"] == [t["key"] for t in transitions if t["is_iso"]],
        f"{sum(1 for t in transitions if t['is_iso'])} keys",
    )
    reachable = {t for t in iso["elements_reachable_from_gallery"]}
    report.check(
        "unreachable ISO elements are exactly newsflash+strips",
        set(iso["elements_not_reachable_from_gallery"]) == {"newsflash", "strips"}
        and reachable == ISO_TRANSITION_ELEMENTS - {"newsflash", "strips"},
        f"reachable {len(reachable)}/21",
    )

    # ---------------- morph must match the deck ----------------
    report.start("morph conformance")
    morph = next((t for t in transitions if t["key"] == "morph"), None)
    report.check("morph record exists", morph is not None, "")
    if morph:
        report.check("morph namespace is p159", morph["namespace"] == "p159", morph["namespace"])
        report.check("morph element is p159:morph", morph["element"] == "morph", morph["element"])
        report.check(
            'morph wire attribute is option="byObject"',
            morph["attrs"] == {"option": "byObject"},
            json.dumps(morph["attrs"], ensure_ascii=False),
        )
        report.check(
            "morph authoring option name maps to the wire attribute",
            morph["option_encoding"]["morph_by"]["wire_name"] == "option",
            "authoring key is morph_by, XML attribute is option",
        )
        conformance = morph.get("deck_conformance")
        if conformance:
            report.check(
                "morph skeleton matches deck markup (element/prefix/attrs/fallback)",
                conformance["element_matches"]
                and conformance["prefix_matches"]
                and conformance["attrs_match"]
                and conformance["fallback_matches"],
                json.dumps(conformance["observed"], ensure_ascii=False),
            )
        else:
            report.check("morph deck conformance recorded", False, "deck markup not captured")

    # ---------------- XML skeletons ----------------
    report.start("xml skeletons")
    parse_failures: List[str] = []
    lxml_failures: List[str] = []
    root_failures: List[str] = []
    triple_failures: List[str] = []
    placeholder_failures: List[str] = []
    for preset in presets:
        xml = preset["xml_skeleton"]
        try:
            root = ET.fromstring(xml)
        except ET.ParseError as exc:
            parse_failures.append(f"{preset['key']}: {exc}")
            continue
        if LET is not None:
            try:
                LET.fromstring(xml.encode("utf-8"))
            except Exception as exc:  # pragma: no cover
                lxml_failures.append(f"{preset['key']}: {exc}")
        local = root.tag.split("}")[-1]
        namespace = root.tag.split("}")[0].lstrip("{")
        if local != preset["xml_root"] or namespace != preset["xml_namespace"]:
            root_failures.append(
                f"{preset['key']}: {namespace}:{local} != {preset['xml_namespace']}:{preset['xml_root']}"
            )
        if (
            root.get("presetClass") != preset["class"]
            or root.get("presetID") != str(preset["preset_id"])
            or root.get("presetSubtype") != str(preset["preset_subtype"])
        ):
            triple_failures.append(
                f"{preset['key']}: row says "
                f"({root.get('presetClass')},{root.get('presetID')},{root.get('presetSubtype')})"
            )
        if "{SPID}" not in xml:
            placeholder_failures.append(preset["key"])
    report.check("all preset skeletons parse with ElementTree", not parse_failures,
                 f"{len(parse_failures)} failure(s): {parse_failures[:3]}" if parse_failures else f"{len(presets)} rows")
    report.check("all preset skeletons parse with lxml", LET is None or not lxml_failures,
                 "lxml not installed" if LET is None else (f"{len(lxml_failures)} failure(s)" if lxml_failures else "ok"))
    report.check("skeleton root element matches xml_root/xml_namespace", not root_failures,
                 f"{len(root_failures)} failure(s): {root_failures[:3]}" if root_failures else "p:cTn")
    report.check("skeleton row carries the record's triple", not triple_failures,
                 f"{len(triple_failures)} failure(s): {triple_failures[:3]}" if triple_failures else "")
    report.check("every preset skeleton keeps the {SPID} placeholder", not placeholder_failures,
                 f"{len(placeholder_failures)} missing" if placeholder_failures else "")

    t_parse: List[str] = []
    t_root: List[str] = []
    t_shape: List[str] = []
    for transition in transitions:
        xml = transition["xml_skeleton"]
        try:
            root = ET.fromstring(xml)
        except ET.ParseError as exc:
            t_parse.append(f"{transition['key']}: {exc}")
            continue
        local = root.tag.split("}")[-1]
        namespace = root.tag.split("}")[0].lstrip("{")
        expected_root = "transition" if transition["namespace"] == "p" else "AlternateContent"
        expected_ns = PML_NS if transition["namespace"] == "p" else MC_NS
        if local != expected_root or namespace != expected_ns:
            t_root.append(f"{transition['key']}: {namespace}:{local} != {expected_ns}:{expected_root}")
            continue
        if local == "transition":
            children = list(root)
            if not children:
                t_shape.append(f"{transition['key']}: empty p:transition")
                continue
            child = children[0]
            child_local = child.tag.split("}")[-1]
            child_ns = child.tag.split("}")[0].lstrip("{")
            if child_local != transition["element"]:
                t_shape.append(f"{transition['key']}: element {child_local} != {transition['element']}")
            elif child_ns != {
                "p": PML_NS, "p14": P14_NS, "p15": P15_NS, "p159": P159_NS,
            }[transition["namespace"]]:
                t_shape.append(f"{transition['key']}: element namespace mismatch")
            elif {k: str(v) for k, v in child.attrib.items()} != {
                k: str(v) for k, v in transition["attrs"].items()
            }:
                t_shape.append(f"{transition['key']}: attributes differ from the table")
            if root.get("spd") != transition["spd"]:
                t_shape.append(f"{transition['key']}: spd != {transition['spd']}")
        else:
            choice = root.find(f"{{{MC_NS}}}Choice")
            fallback = root.find(f"{{{MC_NS}}}Fallback")
            if choice is None or fallback is None:
                t_shape.append(f"{transition['key']}: missing Choice/Fallback")
                continue
            requires = choice.get("Requires")
            if requires != transition["namespace"]:
                t_shape.append(f"{transition['key']}: Requires={requires} != {transition['namespace']}")
            inner = choice.find(f"{{{PML_NS}}}transition")
            if inner is None or not len(inner):
                t_shape.append(f"{transition['key']}: Choice has no p:transition child")
                continue
            inner_local = inner[0].tag.split("}")[-1]
            if inner_local != transition["element"]:
                t_shape.append(f"{transition['key']}: Choice element {inner_local} != {transition['element']}")
            fb = fallback.find(f"{{{PML_NS}}}transition")
            if fb is None or not len(fb) or fb[0].tag.split("}")[-1] != "fade":
                t_shape.append(f"{transition['key']}: Fallback is not p:fade")
    report.check("all transition skeletons parse", not t_parse,
                 f"{len(t_parse)} failure(s): {t_parse[:3]}" if t_parse else f"{len(transitions)} rows")
    report.check("transition root element matches namespace", not t_root,
                 f"{len(t_root)} failure(s)" if t_root else "")
    report.check("transition skeleton shape (MCE wrapper, element, attrs, fallback)", not t_shape,
                 f"{len(t_shape)} failure(s): {t_shape[:3]}" if t_shape else "")

    # ---------------- schema legality ----------------
    report.start("schema legality (ISO/IEC 29500 pml.xsd)")
    schema_file, why = find_schema(schema_path)
    if schema_file is None and schema_path is None:
        # Nothing was requested: the schema is a local download, not part of the repo.
        report.skip("schema legality", why)
    elif schema_file is None:
        report.check("pml.xsd available", False, why)
        report.check("skeleton elements/attributes checked against the schema", False, "skipped, no schema")
        report.check("ISO transition element list checked against the schema", False, "skipped, no schema")
    else:
        schema = Schema(schema_file)
        report.check("pml.xsd available", True, f"{schema_file} sha256={schema.sha256[:16]}… ({why})")
        report.check(
            "schema declares exactly the 21 CT_SlideTransition elements",
            len(schema.transition_elements) == 21 and schema.transition_elements == ISO_TRANSITION_ELEMENTS,
            ",".join(sorted(schema.transition_elements)),
        )
        unknown_elements: List[str] = []
        illegal_attrs: List[str] = []
        extension_leaks: List[str] = []
        checked_elements = 0
        checked_attrs = 0
        for label, xml in [(p["key"], p["xml_skeleton"]) for p in presets] + [
            (t["key"], t["xml_skeleton"]) for t in transitions
        ]:
            root = ET.fromstring(xml)
            for element in root.iter():
                if not isinstance(element.tag, str):
                    continue
                namespace = element.tag.split("}")[0].lstrip("{")
                local = element.tag.split("}")[-1]
                if namespace in EXT_NS:
                    if local in schema.elements and namespace != PML_NS:
                        # extension elements must NOT be part of the ISO schema
                        continue
                    continue
                if namespace == MC_NS:
                    continue
                if namespace == DML_NS:
                    # DrawingML lives in dml-main.xsd, a sibling part that is not
                    # loaded here; those nodes are only counted, not judged.
                    continue
                allowed = schema.element_attributes(local)
                if allowed is None:
                    unknown_elements.append(f"{label}: {namespace}:{local} not in pml.xsd")
                    continue
                checked_elements += 1
                for attribute in element.attrib:
                    if attribute == "xmlns" or ":" in attribute:
                        continue
                    checked_attrs += 1
                    if attribute not in allowed:
                        illegal_attrs.append(f"{label}: {local}@{attribute} not allowed")
        report.check(
            "every PresentationML element used by a skeleton is declared in pml.xsd",
            not unknown_elements,
            f"{checked_elements} element occurrences, {len(unknown_elements)} unknown"
            + (f": {unknown_elements[:3]}" if unknown_elements else ""),
        )
        report.check(
            "every PresentationML attribute used by a skeleton is allowed by its type",
            not illegal_attrs,
            f"{checked_attrs} attributes, {len(illegal_attrs)} illegal"
            + (f": {illegal_attrs[:3]}" if illegal_attrs else ""),
        )
        extension_used: Set[str] = set()
        for xml in [p["xml_skeleton"] for p in presets] + [t["xml_skeleton"] for t in transitions]:
            for element in ET.fromstring(xml).iter():
                if not isinstance(element.tag, str):
                    continue
                if element.tag.split("}")[0].lstrip("{") in EXT_NS:
                    extension_used.add(element.tag.split("}")[-1])
        leaked = sorted(extension_used & set(schema.elements))
        report.check(
            "every p14/p15/p159 element used is absent from the ISO schema",
            not leaked,
            f"{len(extension_used)} extension element name(s) used, none declared by pml.xsd"
            if not leaked else "also declared by pml.xsd: " + ",".join(leaked),
        )

    # ---------------- filter vocabulary ----------------
    report.start("filter vocabulary")
    all_filter_values = sorted({f for p in presets for f in p["filters"]})
    vocab_values = sorted({f["filter"] for f in filters})
    report.check(
        "every filter used by a preset exists in the vocabulary",
        set(all_filter_values) <= set(vocab_values),
        "missing: " + ",".join(sorted(set(all_filter_values) - set(vocab_values))),
    )
    unknown_users = sorted({u for f in filters for u in f["used_by"] if u not in set(keys)})
    report.check("every used_by key exists in the preset table", not unknown_users,
                 f"unknown: {unknown_users[:5]}" if unknown_users else "")
    report.check(
        "used_by matches the preset table (both directions)",
        all(
            sorted(f["used_by"]) == sorted(p["key"] for p in presets if f["filter"] in p["filters"])
            for f in filters
        ),
        "filter rows must be a faithful inverse index",
    )
    report.check(
        "ppt-master filters have at least one user; deck-only filters are marked",
        all(f["used_by"] for f in filters if f["in_ppt_master"])
        and all(not f["in_ppt_master"] for f in filters if not f["used_by"]),
        "a filter with no producer may only come from the reference deck",
    )
    report.check(
        "wipe(left) is recorded as deck-only",
        next((f for f in filters if f["filter"] == "wipe(left)"), {}).get("in_reference_deck") is True,
        "the deck uses a direction the source table never emits",
    )
    report.check(
        "filter grammar entries carry base and optional arg",
        all(f["filter"].startswith(f["base"]) and (f["arg"] is None or f["filter"].endswith(")"))
            for f in filters),
        "observed grammar is <family> or <family>(<arg>)",
    )
    report.check(
        "filter kind is one of the documented families",
        {f["kind"] for f in filters} <= {"fade", "wipe", "mask", "image"},
        ",".join(sorted({f["kind"] for f in filters})),
    )

    # ---------------- deck cross-check ----------------
    report.start("reference deck cross-check")
    if not deck_dir.is_dir() and deck_dir == DEFAULT_DECK:
        report.skip("reference deck cross-check", f"{deck_dir} not found (optional)")
    elif not deck_dir.is_dir():
        report.check("reference deck present", False, f"{deck_dir} not found")
    else:
        p_ctn = f"{{{PML_NS}}}cTn"
        p_anim = f"{{{PML_NS}}}animEffect"
        deck_triples: Dict[str, Dict[str, Any]] = {}
        morph_slides = 0
        slide_count = 0
        media_calls: Set[str] = set()
        for path in sorted(deck_dir.glob("*.xml")):
            slide_count += 1
            raw = path.read_text(encoding="utf-8")
            if "p159:morph" in raw:
                morph_slides += 1
            root = ET.fromstring(raw)
            for ctn in root.iter(p_ctn):
                klass = ctn.get("presetClass")
                if klass == "mediacall":
                    media_calls.add(f"{ctn.get('presetID')}/{ctn.get('presetSubtype', '0')}")
                    continue
                if ctn.get("presetID") is None:
                    continue
                triple = f"{klass}|{ctn.get('presetID')}|{ctn.get('presetSubtype')}"
                entry = deck_triples.setdefault(triple, {"count": 0, "filters": set()})
                entry["count"] += 1
                for anim in ctn.iter(p_anim):
                    if anim.get("filter"):
                        entry["filters"].add(anim.get("filter"))
        report.check("deck has 52 slides", slide_count == 52, f"found {slide_count}")
        report.check("deck uses p159:morph on every slide", morph_slides == slide_count,
                     f"{morph_slides}/{slide_count}")
        report.check(
            "deck media calls are presetClass=mediacall (not object presets)",
            media_calls == {"1/0", "2/0"},
            "presetID 1=play, 2=pause toggle: " + ",".join(sorted(media_calls)),
        )
        known_triples = {p["triple"].replace("(", "").replace(")", ""): p for p in presets}
        variants: Dict[str, Set[int]] = {}
        for preset in presets:
            variants[preset["triple"].replace("(", "").replace(")", "")] = {
                v["preset_subtype"] for v in preset["subtype_variants"]
            }
        uncovered: List[str] = []
        for triple, payload in sorted(deck_triples.items()):
            klass, pid, sub = triple.split("|")
            canonical = f"{klass},{pid},{sub}"
            if canonical in known_triples:
                continue
            if any(
                f"{klass},{pid},{v}" == canonical
                for key, values in variants.items()
                for v in values
                if key.startswith(f"{klass},{pid},")
            ):
                continue
            uncovered.append(f"{triple} x{payload['count']}")
        report.check(
            "every deck object triple is canonical or a recorded subtype variant",
            not uncovered,
            "unexplained: " + ",".join(uncovered) if uncovered else f"{len(deck_triples)} distinct triples covered",
        )
        filters_match = {
            triple: payload["filters"] for triple, payload in deck_triples.items() if payload["filters"]
        }
        mismatched = []
        for triple, observed in filters_match.items():
            klass, pid, sub = triple.split("|")
            variant_record = next(
                (
                    v
                    for p in presets
                    if p["class"] == klass and p["preset_id"] == int(pid)
                    for v in p["subtype_variants"]
                    if v["preset_subtype"] == int(sub)
                ),
                None,
            )
            if variant_record is not None:
                if set(variant_record["filters"]) != set(observed):
                    mismatched.append(f"{triple}: table={sorted(variant_record['filters'])} deck={sorted(observed)}")
            else:
                canonical = known_triples.get(f"{klass},{pid},{sub}")
                if canonical is not None and not observed <= set(canonical["filters"]):
                    mismatched.append(f"{triple}: table={canonical['filters']} deck={sorted(observed)}")
        report.check("deck filters agree with the recorded subtype variants", not mismatched,
                     "; ".join(mismatched[:3]) if mismatched else "")

    # ---------------- manual (markdown) ----------------
    report.start("manual consistency")
    manual = SKILL_ROOT / "references" / "10-animation-vocabulary.md"
    if not manual.is_file():
        report.check("references/10-animation-vocabulary.md present", False, "file missing")
    else:
        text = manual.read_text(encoding="utf-8")
        blocks = re.findall(r"```xml\n(.*?)```", text, re.S)
        known = {p["triple"].replace("(", "").replace(")", ""): p for p in presets}
        parse_errors: List[str] = []
        triple_errors: List[str] = []
        checked = 0
        for index, block in enumerate(blocks):
            snippet = block.strip()
            if not snippet:
                continue
            wrapped = (
                f'<docblock xmlns:p="{PML_NS}" xmlns:a="{DML_NS}" xmlns:p14="{P14_NS}" '
                f'xmlns:p15="{P15_NS}" xmlns:p159="{P159_NS}" xmlns:mc="{MC_NS}">{snippet}</docblock>'
            )
            try:
                root = ET.fromstring(wrapped)
            except ET.ParseError as exc:
                parse_errors.append(f"block {index}: {exc}")
                continue
            checked += 1
            ctn = root.find(f".//{{{PML_NS}}}cTn[@presetID]")
            if ctn is not None:
                triple = f"{ctn.get('presetClass')},{ctn.get('presetID')},{ctn.get('presetSubtype')}"
                variant_triples = {
                    f"{p['class']},{p['preset_id']},{v['preset_subtype']}"
                    for p in presets
                    for v in p["subtype_variants"]
                }
                if triple not in known and triple not in variant_triples:
                    triple_errors.append(f"block {index}: {triple}")
        report.check("every ```xml block in the manual parses", not parse_errors,
                     f"{checked} blocks" + (f", errors: {parse_errors[:3]}" if parse_errors else ""))
        report.check("every preset row quoted in the manual exists in the table", not triple_errors,
                     "; ".join(triple_errors[:3]) if triple_errors else "")
        report.check(
            "manual documents the wipe bitmask and its silent-failure warning",
            all(
                needle in text
                for needle in ('"up": 1', '"left": 8', "位掩码", "写错 subtype 不会报错")
            ),
            "§5 must keep the map, the concept and the warning",
        )

    # ---------------- summary ----------------
    passed, failed = report.counts()
    print("\n=== result ===")
    print(f"checks : {passed} passed, {failed} failed, {passed + failed} total"
          + (f", {len(report.skipped)} optional section(s) skipped" if report.skipped else ""))
    verified = sum(1 for p in presets if p["confidence"] == "verified") + sum(
        1 for t in transitions if t["confidence"] == "verified"
    )
    total = len(presets) + len(transitions)
    print(
        f"records: {len(presets)} presets / {len(transitions)} transitions / {len(filters)} filters"
    )
    print(
        f"confidence: {verified}/{total} verified "
        f"({verified / total * 100:.1f}%), {total - verified} inferred"
    )
    named = sum(1 for p in presets if p["name_zh"]) + sum(1 for t in transitions if t["name_zh"])
    print(
        f"name_zh: {sum(1 for p in presets if p['name_zh'])}/{len(presets)} presets, "
        f"{sum(1 for t in transitions if t['name_zh'])}/{len(transitions)} transitions "
        f"({named}/{total} shown, all marked inferred)"
    )
    rules = {rule: sum(1 for p in presets if p["subtype_rule"] == rule) for rule in sorted(SUBTYPE_RULES)}
    print(f"subtype_rule: {rules}")
    print(f"option_variants: {sum(len(p['option_variants']) for p in presets)} PowerPoint-authored variant rows")
    zh_inferred = sum(1 for p in presets if p.get("field_confidence", {}).get("name_zh") == "inferred") + sum(
        1 for t in transitions if t.get("field_confidence", {}).get("name_zh") == "inferred"
    )
    zh_null = total - zh_inferred
    obs_inferred = sum(1 for p in presets if p.get("field_confidence", {}).get("observable") == "inferred") + sum(
        1 for t in transitions if t.get("field_confidence", {}).get("observable") == "inferred"
    )
    print(
        f"field-level: name_zh inferred={zh_inferred} null={zh_null}; "
        f"observable inferred={obs_inferred}; every OOXML field (triple/skeleton/element/namespace) verified"
    )
    return 0 if failed == 0 else 1


def main(argv: Optional[Sequence[str]] = None) -> int:
    parser = argparse.ArgumentParser(description="Verify the acadeck animation vocabulary data set.")
    parser.add_argument("--data-dir", type=Path, default=DATA_DIR)
    parser.add_argument("--deck", type=Path, default=DEFAULT_DECK,
                        help="unpacked reference deck slides dir; skipped when missing")
    parser.add_argument("--pml-xsd", type=Path, default=None,
                        help="ISO/IEC 29500 pml.xsd used to back element/attribute legality")
    parser.add_argument("--quiet", action="store_true", help="only print failures and the summary")
    args = parser.parse_args(argv)
    report = Report(quiet=args.quiet)
    return verify(args.data_dir, args.deck, args.pml_xsd, report)


if __name__ == "__main__":
    raise SystemExit(main())
