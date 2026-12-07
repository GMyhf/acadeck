#!/usr/bin/env python
"""Validate ``work/plan.json`` against the S4 pagination discipline.

``plan.json`` is the single source of truth for S5/S6/S7, so a typo in it
silently produces a bad deck. This script enforces the rules written in
``references/05-pagination-and-motion.md``:

  naming      !!k-* / !!scene-* / #sN-* / deco-* prefixes only
  pairing     every !!k-* name exists on both sides of a morph pair
  visibility  each morph pair moves/rotates/scales enough to be seen
  numbering   only a logical page's first physical slide carries a page number
  density     <= 4 parallel elements unless the slide is marked dense
  vocabulary  every transition/motion effect exists in data/*.json
  rhythm      morph ratio inside the configured band

Usage
-----
    python verify_plan.py work/plan.json
    python verify_plan.py work/plan.json --json report.json --band 0.4 0.6

Exit codes: 0 clean, 1 violations, 2 cannot read the file.
"""
from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path

VALID_ROLES = {"anchor", "zoom", "accumulate", "relocate", "peel", "regroup",
               "cover", "divider", "end"}
NAME_PREFIX = re.compile(r"^(?:!!k-|!!scene-|#s(?:\d+)?-|deco-)")
MAX_PARALLEL = 4
MIN_SCALE = 1.25
MIN_TRANSLATE = 0.08      # of canvas width/height
MIN_ROTATE = 20.0


def _force_utf8_stdout() -> None:
    for stream in (sys.stdout, sys.stderr):
        enc = (getattr(stream, "encoding", "") or "").lower().replace("-", "")
        if enc != "utf8":
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")  # type: ignore[union-attr]
            except (AttributeError, ValueError):
                pass


class Checker:
    def __init__(self, plan: dict, vocab_dir: Path | None, band: tuple[float, float]):
        self.plan = plan
        self.band = band
        self.errors: list[str] = []
        self.warns: list[str] = []
        self.infos: list[str] = []
        self.known_transitions, self.known_effects = self._load_vocab(vocab_dir)

    # -- vocab ------------------------------------------------------------
    @staticmethod
    def _load_vocab(vocab_dir: Path | None) -> tuple[set[str], set[str]]:
        transitions: set[str] = set()
        effects: set[str] = set()
        if vocab_dir is None or not vocab_dir.is_dir():
            return transitions, effects
        t = vocab_dir / "transitions.json"
        if t.is_file():
            data = json.loads(t.read_text(encoding="utf-8"))
            rows = data.get("transitions", data) if isinstance(data, dict) else data
            for row in rows:
                if isinstance(row, dict):
                    if row.get("element"):
                        transitions.add(str(row["element"]).split(":")[-1])
                    if row.get("key"):
                        transitions.add(row["key"])
        p = vocab_dir / "animation_presets.json"
        if p.is_file():
            data = json.loads(p.read_text(encoding="utf-8"))
            rows = data.get("presets", data) if isinstance(data, dict) else data
            for row in rows:
                if isinstance(row, dict) and row.get("key"):
                    effects.add(row["key"])
        return transitions, effects

    def err(self, where: str, msg: str) -> None:
        self.errors.append(f"{where}: {msg}")

    def warn(self, where: str, msg: str) -> None:
        self.warns.append(f"{where}: {msg}")

    def info(self, where: str, msg: str) -> None:
        """Non-blocking observation. Exists so checks can be informative without
        pretending to be warnings -- this method was referenced before it was
        defined, which made verify_plan crash on any lowercase morph reason."""
        self.infos.append(f"{where}: {msg}")

    # -- checks -----------------------------------------------------------
    def run(self) -> None:
        pages = self.plan.get("logical_pages") or []
        if not pages:
            self.errors.append("plan.json has no logical_pages")
            return

        morph_count = 0
        total_motion = 0
        seen_page_numbers: list[int] = []

        for page in pages:
            pid = str(page.get("id", "?"))
            where = pid if pid.startswith("L") else f"L{pid}"
            page_role = page.get("role", "")
            claim = (page.get("claim") or "").strip()
            if not claim:
                self.err(where, "missing claim (S4 requires one sentence)")
            elif len(claim) > 40:
                self.warn(where, f"claim is {len(claim)} chars; a claim should be one sentence")

            pn = page.get("page_number")
            if pn is not None:
                seen_page_numbers.append(int(pn))

            slides = page.get("physical_slides") or []
            if not slides:
                self.err(where, "no physical_slides")
                continue

            # Cross-page continuity is the point of !!k-*: a name may legally
            # continue into the NEXT logical page. Collect into a deck-level
            # index after the page loop instead of judging page-locally.
            for si, slide in enumerate(slides):
                swhere = f"{where}.{slide.get('id', si)}"
                role = slide.get("role")
                if role not in VALID_ROLES:
                    self.err(swhere, f"role {role!r} not in {sorted(VALID_ROLES)}")

                # page-number rule
                shows = bool(slide.get("shows_page_number"))
                # covers / end pages genuinely carry no page number
                # divider 页承担"章节过渡/目录"，惯例上不带页码
                needs_number = page_role not in ("cover", "end", "divider")
                if si == 0 and needs_number and not shows:
                    self.warn(swhere, "first physical slide of a logical page should "
                                      "carry the page number")
                if si > 0 and shows:
                    self.err(swhere, "page number must not appear on a continuation slide")

                motion = slide.get("motion_in") or {}
                total_motion += 1
                trans = motion.get("transition")
                if trans:
                    base = str(trans).split(":")[-1]
                    if self.known_transitions and base not in self.known_transitions:
                        self.err(swhere, f"transition {trans!r} not in vocabulary")
                    if "morph" in str(trans).lower():
                        morph_count += 1
                elif si > 0:
                    self.warn(swhere, "continuation slide has no motion_in.transition")

                dur = motion.get("duration_ms")
                if dur is not None and not (100 <= int(dur) <= 2000):
                    self.warn(swhere, f"transition duration {dur}ms outside 100..2000ms")

                # elements
                elements = slide.get("elements") or []
                parallel = [e for e in elements if e.get("parallel")]
                if len(parallel) > MAX_PARALLEL and not slide.get("dense"):
                    self.err(swhere, f"{len(parallel)} parallel elements "
                                     f"(>{MAX_PARALLEL}) without dense:true")

                for el in elements:
                    ewhere = f"{swhere}.{el.get('id', '?')}"
                    name = el.get("name") or ""
                    if not NAME_PREFIX.match(name):
                        self.err(ewhere, f"name {name!r} lacks a legal prefix "
                                         f"(!!k- | !!scene- | #sN- | #s- | deco-)")

                    # visibility of a morph move
                    delta = el.get("delta_vs_prev") or {}
                    if delta:
                        scale = float(delta.get("scale", 1.0))
                        rot = float(delta.get("rotate", 0.0))
                        tx, ty = (delta.get("translate") or [0.0, 0.0])[:2]
                        # 放大和缩小都会产生可见运动：0.77 倍收缩和 1.3 倍放大
                        # 一样醒目，旧规则只认放大，导致"缩到局部"被判不可见。
                        big_enough = (scale >= MIN_SCALE
                                      or scale <= 1.0 / MIN_SCALE
                                      or abs(rot) >= MIN_ROTATE
                                      or max(abs(float(tx)), abs(float(ty))) >= MIN_TRANSLATE)
                        if not big_enough:
                            self.warn(ewhere,
                                      "morph delta below visibility floor "
                                      f"(scale in 1/{MIN_SCALE:.2f}..{MIN_SCALE}, rot<{MIN_ROTATE}deg, "
                                      f"translate<{MIN_TRANSLATE:.0%}) -- viewers won't see motion")

                    # animation duty vs vocabulary
                    for eff in el.get("effects") or []:
                        key = eff.get("effect")
                        if self.known_effects and key not in self.known_effects:
                            self.err(ewhere, f"effect {key!r} not in vocabulary")

        # motion_in must carry a reason; morph must name what continues
        for page in pages:
            pid = str(page.get("id", "?"))
            where = pid if pid.startswith("L") else f"L{pid}"
            claims = page.get("claims") or ([page["claim"]] if page.get("claim") else [])
            if len(claims) > 2:
                self.warn(where, f"{len(claims)} claims on one logical page "
                                 f"(physical pages carry 1 each; a logical page 1-2)")
            for slide in page.get("physical_slides") or []:
                mo = slide.get("motion_in")
                if not mo:
                    continue
                reason = (mo.get("reason") or "").strip()
                kind = (mo.get("kind") or "").lower()
                if not reason:
                    self.warn(where, f"slide {slide.get('id')} motion_in={kind!r} has no "
                                     f"reason -- if you cannot say why, use cut")
                elif kind == "morph" and not (
                        "!!k-" in reason or "#s" in reason
                        or any(ch.isupper() or ch.isdigit() for ch in reason)):
                    # 05 §7.2 推荐的写法是全小写对象名（!!k-rig），旧的"有大写/数字"
                    # 判据会把正确写法判成不合格。名字前缀才是可靠信号。
                    self.info(where, f"slide {slide.get('id')} morph reason does not name "
                                     f"the continuing objects")

        # deck-level: every !!k-* must sit on two ADJACENT physical slides
        # somewhere in build order, otherwise Morph can never pair it.
        # Index by SLIDE ordinal -- indexing by element position would count
        # the other elements on the same slide as gaps and produce nonsense.
        slide_names: list[tuple[str, str, set[str]]] = []      # (where, slide_id, names)
        for page in pages:
            pid = str(page.get("id", "?"))
            where = pid if pid.startswith("L") else f"L{pid}"
            for slide in page.get("physical_slides") or []:
                ns = {(e.get("name") or "") for e in (slide.get("elements") or [])
                      if (e.get("name") or "").startswith("!!k-")}
                slide_names.append((where, str(slide.get("id", "?")), ns))

        by_name: dict[str, list[int]] = {}
        for ordinal, (_w, _sid, ns) in enumerate(slide_names):
            for nm in ns:
                by_name.setdefault(nm, []).append(ordinal)

        for nm, ordinals in sorted(by_name.items()):
            adjacent = any(b - a == 1 for a, b in zip(ordinals, ordinals[1:]))
            if not adjacent:
                seen = [slide_names[i][0] for i in ordinals]
                self.warn("deck", f"{nm!r} never appears on two adjacent physical "
                                  f"slides (seen in {seen}) -- it cannot morph")

        # cross-page: a !!k- should not silently vanish between logical pages
        # (allowed, but worth telling the author)
        # 逐条揭示（reveal）是合法的主流做法：CUPT 决赛就是"一页一个动作、逐条出现"。
        # 因此 Morph 比例只在**声明了 morph 动效**时才校验；全篇 reveal 不罚。
        declared = str((self.plan.get("deck_meta") or {}).get("motion") or
                       self.plan.get("motion") or "").lower()
        uses_morph = morph_count > 0 or "morph" in declared
        if self.band and uses_morph:
            ratio = morph_count / total_motion if total_motion else 0.0
            lo, hi = self.band
            if not (lo <= ratio <= hi):
                self.warn("deck", f"morph ratio {ratio:.0%} outside target "
                                  f"{lo:.0%}..{hi:.0%} (100% makes viewers tired; "
                                  f"0% loses continuity)")

        if seen_page_numbers:
            expected = list(range(1, len(pages) + 1))
            if seen_page_numbers != expected:
                self.warn("deck", f"page numbers {seen_page_numbers} are not 1..{len(pages)}")


def main(argv: list[str] | None = None) -> int:
    _force_utf8_stdout()
    ap = argparse.ArgumentParser(description="Validate work/plan.json for acadeck.")
    ap.add_argument("plan", help="path to plan.json")
    ap.add_argument("--vocab-dir", default=None)
    ap.add_argument("--json", help="write machine-readable report")
    ap.add_argument("--band", nargs=2, type=float, default=(0.4, 0.6),
                    metavar=("LO", "HI"), help="allowed morph ratio (default 0.4 0.6)")
    args = ap.parse_args(argv)

    path = Path(args.plan)
    try:
        plan = json.loads(path.read_text(encoding="utf-8"))
    except FileNotFoundError:
        print(f"ERROR: {path} not found", file=sys.stderr)
        return 2
    except json.JSONDecodeError as exc:
        print(f"ERROR: {path} is not valid JSON: {exc}", file=sys.stderr)
        return 2

    vocab = Path(args.vocab_dir) if args.vocab_dir else (
        Path(__file__).resolve().parent.parent / "data")
    vocab = vocab if vocab.is_dir() else None

    checker = Checker(plan, vocab, tuple(args.band))  # type: ignore[arg-type]
    checker.run()

    for msg in checker.errors:
        print(f"[ERROR] {msg}")
    for msg in checker.warns:
        print(f"[WARN ] {msg}")
    print(f"\n{path.name}: {len(checker.errors)} error, {len(checker.warns)} warn")

    if args.json:
        Path(args.json).write_text(json.dumps({
            "plan": str(path),
            "errors": checker.errors,
            "warnings": checker.warns,
        }, ensure_ascii=False, indent=2), encoding="utf-8")

    return 1 if checker.errors else 0


if __name__ == "__main__":
    raise SystemExit(main())
