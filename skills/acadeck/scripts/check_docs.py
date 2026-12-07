#!/usr/bin/env python
"""Keep the documentation honest: links, declared counts, and named files.

Docs rot silently. Two failures have already happened in this repo:

* the roadmap kept 7 rows marked "not started" for files that were finished;
* `verify_deck` claimed to check something it did not.

This checks the mechanical part of that problem:

1. **links** -- every relative ``*.md`` link resolves;
2. **named scripts** -- every ``scripts/xxx.py`` mentioned in any markdown exists;
3. **declared counts** -- a line like ``面向执行 agent 的 19 份手册`` must match the
   real number of files in the directory it talks about.

Judgement-based claims ("this is done") cannot be checked mechanically; that is
what the review stages are for. This tool only catches the objectively wrong.

Usage
-----
    python check_docs.py                  # everything
    python check_docs.py --links-only
    python check_docs.py --quiet

Exit codes: 0 clean, 1 problems found, 2 nothing to check.
"""
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
ROOT = HERE.parents[2]
SKILL = ROOT / "skills" / "acadeck"

SKIP_DIRS = {".git", ".recon", "output", "work", "__pycache__", ".pytest_cache"}


def _force_utf8_stdout() -> None:
    for stream in (sys.stdout, sys.stderr):
        enc = (getattr(stream, "encoding", "") or "").lower().replace("-", "")
        if enc != "utf8":
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")  # type: ignore[union-attr]
            except (AttributeError, ValueError):
                pass


def markdown_files() -> list[Path]:
    out = []
    for p in ROOT.rglob("*.md"):
        if any(part in SKIP_DIRS for part in p.relative_to(ROOT).parts):
            continue
        out.append(p)
    return sorted(out)


def check_links(files: list[Path]) -> list[str]:
    bad = []
    for md in files:
        text = md.read_text(encoding="utf-8", errors="ignore")
        text = re.sub(r"`[^`\n]*`", "", text)   # `![](...)` in inline code is not a link
        for m in re.finditer(r"\]\(([^)\s]+)\)", text):
            target = m.group(1)
            if target.startswith(("http://", "https://", "mailto:", "#")):
                continue
            target = target.split("#", 1)[0]
            if not target or target.startswith("<"):
                continue
            if not (md.parent / target).resolve().exists():
                bad.append(f"{md.relative_to(ROOT)} -> {target}")
    return bad


def check_script_mentions(files: list[Path]) -> list[str]:
    bad = []
    for md in files:
        text = md.read_text(encoding="utf-8", errors="ignore")
        for m in re.finditer(r"scripts/([A-Za-z0-9_]+\.py)", text):
            name = m.group(1)
            if not (SKILL / "scripts" / name).exists():
                bad.append(f"{md.relative_to(ROOT)} mentions scripts/{name} (missing)")
    return bad


# Only *current-state* claims are checked. A changelog line such as
# "新增 3 份手册" records a past action and must not be read as a total.
COUNT_RULES = [
    (re.compile(r"面向执行 agent 的\s*(\d+)\s*份"), SKILL / "references", "*.md"),
    (re.compile(r"references/\s*\S*?(\d+)\s*份手册"), SKILL / "references", "*.md"),
]


def check_declared_counts(files: list[Path]) -> list[str]:
    bad = []
    for md in files:
        text = md.read_text(encoding="utf-8", errors="ignore")
        for pattern, directory, glob in COUNT_RULES:
            for m in pattern.finditer(text):
                claimed = int(m.group(1))
                actual = len(list(directory.glob(glob)))
                if claimed != actual:
                    bad.append(f"{md.relative_to(ROOT)} claims {claimed} 份手册, "
                               f"{directory.name} has {actual}")
    return bad


def main(argv: list[str] | None = None) -> int:
    _force_utf8_stdout()
    ap = argparse.ArgumentParser(description="Check docs against reality.")
    ap.add_argument("--links-only", action="store_true")
    ap.add_argument("--quiet", action="store_true")
    args = ap.parse_args(argv)

    files = markdown_files()
    if not files:
        print("ERROR: no markdown found", file=sys.stderr)
        return 2

    problems: list[tuple[str, list[str]]] = []
    problems.append(("broken links", check_links(files)))
    if not args.links_only:
        problems.append(("missing named scripts", check_script_mentions(files)))
        problems.append(("declared counts", check_declared_counts(files)))

    total = 0
    for label, items in problems:
        if items:
            total += len(items)
            print(f"{label}: {len(items)} problem(s)")
            for i in items:
                print(f"  - {i}")
    if not total:
        if not args.quiet:
            print(f"docs clean: {len(files)} markdown files, 0 problems")
        return 0
    return 1


if __name__ == "__main__":
    raise SystemExit(main())
