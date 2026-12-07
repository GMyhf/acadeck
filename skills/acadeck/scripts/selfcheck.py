#!/usr/bin/env python
"""One command for "is this deck acceptable?" -- the single self-check entry.

Why this exists
---------------
A zero-context agent reported: "自检分散在 4 个文件、无单一入口；run_tests.py
文档从未让跑". That is a design failure, not a user error -- if finishing the job
requires knowing four commands and their flag combinations, most agents will run
one of them and call it done.

The naming row goes through PowerPoint (``name_shapes.py`` reads ``Shape.Name``
over COM, the same path the rename itself uses); if no PowerPoint can be bound it
falls back to reading the package offline and says so in the table
(``naming(offline)``) -- a downgrade is reported, never hidden.

This runs every check that applies to a finished deck and prints one table:

    python selfcheck.py --deck output/x.pptx                 # deck only
    python selfcheck.py --deck output/x.pptx --plan plan.json # + plan contract
    python selfcheck.py --deck output/x.pptx --strict         # warnings count as failures

Exit codes: 0 acceptable, 1 problems found, 2 cannot run.
"""
from __future__ import annotations

import argparse
import re
import subprocess
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent


def _utf8() -> None:
    for stream in (sys.stdout, sys.stderr):
        enc = (getattr(stream, "encoding", "") or "").lower().replace("-", "")
        if enc != "utf8":
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")  # type: ignore[union-attr]
            except (AttributeError, ValueError):
                pass


def run(script: str, *args: str, timeout: float = 180.0) -> tuple[int, str]:
    cmd = [sys.executable, str(HERE / script), *args]
    try:
        proc = subprocess.run(cmd, capture_output=True, timeout=timeout)
    except subprocess.TimeoutExpired:
        return 2, f"ERROR: {script} timed out after {timeout:g}s"
    text = (proc.stdout or b"").decode("utf-8", "replace")
    text += (proc.stderr or b"").decode("utf-8", "replace")
    return proc.returncode, text


def main(argv: list[str] | None = None) -> int:
    _utf8()
    ap = argparse.ArgumentParser(
        description="Single self-check entry for a deck "
                    "(naming is read through COM Shape.Name).")
    ap.add_argument("--deck", required=True)
    ap.add_argument("--plan")
    ap.add_argument("--strict", action="store_true",
                    help="warnings also fail the run")
    ap.add_argument("--quiet", action="store_true")
    args = ap.parse_args(argv)

    deck = Path(args.deck)
    if not deck.is_file():
        print(f"ERROR: no such deck: {deck}", file=sys.stderr)
        return 2

    rows: list[tuple[str, str, str, int]] = []      # (check, verdict, detail, code)
    blocks = warns = 0

    # 1. structural contract（带 --plan 时规则更多，标签要写清，否则"1 warn"
    # 与"12 warn"看着像同一个检查自相矛盾）
    vargs = ["--quiet"] if not args.plan else []
    if args.plan:
        code, text = run("verify_deck.py", str(deck), "--plan", args.plan)
    else:
        code, text = run("verify_deck.py", str(deck))
    m = re.search(r"(\d+) block, (\d+) warn", text)
    if m:
        b, w = int(m.group(1)), int(m.group(2))
        blocks, warns = b, w
        label = "verify_deck(--plan)" if args.plan else "verify_deck"
        rows.append((label, "PASS" if b == 0 else "FAIL",
                     f"{b} block / {w} warn", code))
    else:
        rows.append(("verify_deck", "ERROR", text.strip().splitlines()[-1][:60]
                     if text.strip() else "no output", code))

    # 2. design quality (advisory)
    code, text = run("score_layout.py", str(deck))
    m = re.search(r"平均 (\d+) 分", text)
    if m:
        score = int(m.group(1))
        rows.append(("score_layout", "PASS" if score >= 85 else "WARN",
                     f"{score} 分", code))
    else:
        rows.append(("score_layout", "ERROR", "no score parsed", code))

    # 3. canvas leakage / transitions
    code, text = run("probe_deck.py", str(deck))
    if "Traceback" in text:
        rows.append(("probe_deck", "ERROR", text.strip().splitlines()[-1][:60], code))
    else:
        leaked = "画布外" in text and re.search(r"画布外[^\d]*(\d+)", text)
        n = int(leaked.group(1)) if leaked else 0
        rows.append(("probe_deck", "PASS" if n == 0 else "WARN",
                     f"画布外 {n}", code))

    # 4. plan contract (optional)
    if args.plan:
        code, text = run("verify_plan.py", args.plan)
        m = re.search(r"(\d+) error, (\d+) warn", text)
        if m:
            e, w = int(m.group(1)), int(m.group(2))
            rows.append(("verify_plan", "PASS" if e == 0 else "FAIL",
                         f"{e} error / {w} warn", code))
        else:
            rows.append(("verify_plan", "ERROR",
                         text.strip().splitlines()[-1][:60] if text.strip() else "no output",
                         code))

    # 4b. copy rules (offline): defensive sentences, 对举, fake transitions
    code, text = run("check_copy.py", "--deck", str(deck), "--quiet")
    m = re.search(r"(\d+) warn", text)
    if m:
        n = int(m.group(1))
        rows.append(("check_copy", "PASS" if n == 0 else "WARN",
                     f"{n} warn", code))

    # 4c. style metrics (offline): decoration / figures / cadence
    style_args = ["--deck", str(deck)]
    if args.plan:
        style_args += ["--plan", args.plan, "--mode", "cupt"]
    code, stext = run("probe_style.py", *style_args)
    deco = "?"
    cad = "n/a"
    for line in stext.splitlines():
        t = line.strip()
        if t.startswith("装饰"):
            deco = t.split()[1]
        elif t.startswith("节奏"):
            parts = t.split()
            cad = " ".join(parts[1:3]) if len(parts) > 2 else "n/a"
    rows.append(("probe_style", "PASS", f"装饰 {deco}, 节奏 {cad}", code))

    # 4d. process: did each page get made, rendered, finished?
    code, ltext = run("check_build_log.py", "--deck", str(deck))
    looked = "n/a"
    for line in ltext.splitlines():
        if "页做到" in line:
            looked = line.strip()
    rows.append(("check_build_log", "PASS" if code == 0 else "WARN", looked, code))

    # 5. naming debt -- COM first (same path as the rename), offline read only
    #    when PowerPoint cannot be bound. The row label says which one answered.
    code, text = run("name_shapes.py", str(deck))
    label = "naming(COM)"
    if code == 2 and "COM rename unavailable" in text:
        code, text = run("name_shapes.py", str(deck), "--offline")
        label = "naming(offline)"
    m = re.search(r"(\d+) shape\(s\) would be renamed", text)
    if m:
        n = int(m.group(1))
        rows.append((label, "PASS" if n == 0 else "WARN",
                     f"{n} 个默认名", code))
    else:
        tail = text.strip().splitlines()[-1][:60] if text.strip() else "no output"
        rows.append((label, "ERROR", tail, code))

    width = max(len(r[0]) for r in rows)
    print(f"\n自检 · {deck.name}")
    print("-" * (width + 34))
    for check, verdict, detail, _code in rows:
        print(f"  {check:<{width}}  {verdict:<5}  {detail}")
    print("-" * (width + 34))

    bad = [r for r in rows if r[1] in ("FAIL", "ERROR")]
    if args.strict:
        bad += [r for r in rows if r[1] == "WARN"]
    if bad:
        print(f"  -> {len(bad)} 项需要处理：{', '.join(r[0] for r in bad)}")
        return 1
    print("  -> 可以交付"
          + ("（strict 模式下仍有告警）" if warns else ""))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
