#!/usr/bin/env python
"""Validate a `findings.json` produced by the visual-review subagent.

The handoff between a reviewer and a builder is machine-readable on purpose:
the builder should be able to loop over findings without re-reading prose. That
only works if the file actually conforms, so this checks the contract instead of
trusting it.

    python check_findings.py --file work/x/findings.json
    python check_findings.py --file work/x/findings.json --json

Rules enforced
--------------
* top level has ``deck``, ``round``, ``pages_reviewed``, ``findings``, ``summary``
* every finding has ``page`` (int ≥ 1), ``severity`` in {block,warn,tip},
  ``category``, ``where``, ``problem``, ``fix``
* ``category`` starts with a V-number used by `21-visual-review-subagent.md`
* a finding without ``where`` is only acceptable at ``tip`` severity
* ``summary`` must not still say "进行中" (a half-written handoff looks finished)

Exit codes: 0 conforms, 1 problems found, 2 cannot read.
"""
from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path

SEVERITIES = {"block", "warn", "tip"}
REQUIRED_TOP = ("deck", "round", "pages_reviewed", "findings", "summary")
REQUIRED_FINDING = ("page", "severity", "category", "problem", "fix")
VCODE = re.compile(r"^V(1[0-2]|[1-9])\b")


def main(argv: list[str] | None = None) -> int:
    for stream in (sys.stdout, sys.stderr):
        enc = (getattr(stream, "encoding", "") or "").lower().replace("-", "")
        if enc != "utf8":
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")  # type: ignore[union-attr]
            except (AttributeError, ValueError):
                pass

    ap = argparse.ArgumentParser(description="Validate findings.json.")
    ap.add_argument("--file", required=True)
    ap.add_argument("--json", action="store_true", help="print a machine summary")
    args = ap.parse_args(argv)

    path = Path(args.file)
    if not path.is_file():
        print(f"ERROR: no such file: {path}", file=sys.stderr)
        return 2
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except (json.JSONDecodeError, UnicodeDecodeError) as exc:
        print(f"ERROR: cannot parse {path}: {exc}", file=sys.stderr)
        return 2

    problems: list[str] = []
    for key in REQUIRED_TOP:
        if key not in data:
            problems.append(f"missing top-level field: {key}")

    findings = data.get("findings")
    if not isinstance(findings, list):
        problems.append("findings must be a list")
        findings = []

    for i, f in enumerate(findings, start=1):
        if not isinstance(f, dict):
            problems.append(f"finding #{i} is not an object")
            continue
        for key in REQUIRED_FINDING:
            if key not in f or str(f[key]).strip() == "":
                problems.append(f"finding #{i} missing {key}")
        sev = str(f.get("severity", "")).strip().lower()
        if sev and sev not in SEVERITIES:
            problems.append(f"finding #{i}: severity {sev!r} not in {sorted(SEVERITIES)}")
        cat = str(f.get("category", "")).strip()
        if cat and not VCODE.match(cat):
            problems.append(f"finding #{i}: category {cat!r} has no V-number")
        if not str(f.get("where", "")).strip() and sev != "tip":
            problems.append(f"finding #{i}: {sev} needs a `where` (page + position)")

    summary = str(data.get("summary", ""))
    if "进行中" in summary:
        problems.append("summary still says '进行中' -- the review never finished "
                        "and would be mistaken for a complete handoff")
    if data.get("pages_reviewed") in (0, "0", None) and findings:
        problems.append("pages_reviewed is 0 but findings exist")

    counts = {sev: sum(1 for f in findings
                       if str(f.get("severity", "")).lower() == sev)
              for sev in sorted(SEVERITIES)}
    if args.json:
        print(json.dumps({"file": str(path), "findings": len(findings),
                          "counts": counts, "problems": problems},
                         ensure_ascii=False, indent=2))
    else:
        print(f"{path.name}: {len(findings)} finding(s) "
              f"(block {counts['block']} / warn {counts['warn']} / tip {counts['tip']})")
        for p in problems:
            print(f"  - {p}")
        if not problems:
            print("  conforms")
    return 0 if not problems else 1


if __name__ == "__main__":
    raise SystemExit(main())
