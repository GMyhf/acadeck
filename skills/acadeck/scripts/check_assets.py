#!/usr/bin/env python
"""Validate the asset library: every icon in the index must exist and be licensed.

`assets/icons/index.json` is generated, but nothing stopped it from drifting away
from the files on disk (a renamed SVG, a deleted icon, a missing licence entry).
This check is cheap and offline, so it runs in CI.

Checks
------
1. every ``file`` in ``index.json`` exists under ``assets/icons/``;
2. every SVG on disk is referenced by the index (no orphans);
3. every entry carries a non-empty ``name`` and the library keeps a LICENSE file;
4. optionally ``--strict`` also requires ``keywords`` on every entry (searchability).

Usage
-----
    python check_assets.py
    python check_assets.py --strict --quiet

Exit codes: 0 clean, 1 problems, 2 nothing to check.
"""
from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
ASSETS = HERE.parent / "assets"


def _force_utf8_stdout() -> None:
    for stream in (sys.stdout, sys.stderr):
        enc = (getattr(stream, "encoding", "") or "").lower().replace("-", "")
        if enc != "utf8":
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")  # type: ignore[union-attr]
            except (AttributeError, ValueError):
                pass


def main(argv: list[str] | None = None) -> int:
    _force_utf8_stdout()
    ap = argparse.ArgumentParser(description="Validate the icon asset library.")
    ap.add_argument("--strict", action="store_true",
                    help="also require keywords on every entry")
    ap.add_argument("--quiet", action="store_true")
    args = ap.parse_args(argv)

    index_path = ASSETS / "icons" / "index.json"
    if not index_path.is_file():
        print(f"ERROR: {index_path} not found", file=sys.stderr)
        return 2

    try:
        index = json.loads(index_path.read_text(encoding="utf-8"))
    except json.JSONDecodeError as exc:
        print(f"ERROR: index.json is not valid JSON: {exc}", file=sys.stderr)
        return 2

    entries = index.get("icons") if isinstance(index, dict) else index
    if not isinstance(entries, list) or not entries:
        print("ERROR: index.json has no icon entries", file=sys.stderr)
        return 2

    problems: list[str] = []
    referenced: set[str] = set()

    for i, entry in enumerate(entries):
        if not isinstance(entry, dict):
            problems.append(f"entry #{i} is not an object")
            continue
        name = (entry.get("name") or "").strip()
        rel = (entry.get("file") or "").strip()
        if not name:
            problems.append(f"entry #{i} has no name")
        if not rel:
            problems.append(f"entry #{i} ({name or '?'}) has no file")
            continue
        referenced.add(rel)
        target = (ASSETS / "icons" / rel).resolve()
        if not target.is_file():
            problems.append(f"{name or '?'}: missing file {rel}")
        if args.strict and not (entry.get("keywords") or entry.get("tags")):
            problems.append(f"{name or '?'}: no keywords (search will not find it)")

    on_disk = {p.name for p in (ASSETS / "icons").glob("*.svg")}
    for orphan in sorted(on_disk - referenced):
        problems.append(f"{orphan}: on disk but not in index.json")

    if not (ASSETS / "icons" / "LICENSE.md").is_file():
        problems.append("LICENSE.md is missing next to the icons")

    if problems:
        print(f"icon library: {len(problems)} problem(s)")
        for p in problems[:20]:
            print(f"  - {p}")
        if len(problems) > 20:
            print(f"  … {len(problems) - 20} more")
        return 1

    if not args.quiet:
        print(f"icon library clean: {len(entries)} entries, {len(on_disk)} svg files")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
