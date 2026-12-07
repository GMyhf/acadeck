#!/usr/bin/env python
"""One entry point for every check in this skill, split by what it needs.

Two groups, because they have completely different requirements:

``offline``
    Pure parsing: vocabulary integrity, XML verification, layout scoring,
    template scanning, doc-link checking, byte-compilation. Runs anywhere
    (CI's standard runners included) -- no Office, no display.

``com``
    Anything that actually drives Microsoft PowerPoint: the driver contract
    tests and the template negative tests. Needs Windows + a licensed Office
    install. On a machine without it these are reported as **skipped**, never as
    passed -- a silent pass would be worse than no test.

Exit codes
----------
0  every selected check passed (or ``com`` was skipped and not required)
1  at least one check failed
2  a required group was unavailable

Usage
-----
    python run_tests.py                     # all, com skipped if unavailable
    python run_tests.py --group offline
    python run_tests.py --group com --require com
    python run_tests.py --list
"""
from __future__ import annotations

import argparse
import json
import os
import subprocess
import sys
from dataclasses import dataclass, field
from pathlib import Path

HERE = Path(__file__).resolve().parent
ROOT = HERE.parents[2]

sys.path.insert(0, str(HERE))


def _force_utf8_stdout() -> None:
    for stream in (sys.stdout, sys.stderr):
        enc = (getattr(stream, "encoding", "") or "").lower().replace("-", "")
        if enc != "utf8":
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")  # type: ignore[union-attr]
            except (AttributeError, ValueError):
                pass


@dataclass
class Check:
    name: str
    group: str                     # offline | com
    argv: list[str]
    needs: tuple[str, ...] = ()    # extra files that must exist
    note: str = ""
    env: dict = field(default_factory=dict)   # per-check environment overrides


def _com_env() -> dict:
    """COM suites must actually close PowerPoint, unlike interactive builds."""
    env = dict(os.environ)
    env["ACADECK_CLOSE_PPT"] = "1"
    return env


def _py(script: str, *args: str) -> list[str]:
    return [sys.executable, str(HERE / script), *args]


def build_checks() -> list[Check]:
    from build_vocab import DEFAULT_PPT_MASTER
    from latex_to_omml import find_xsl

    checks: list[Check] = [
        Check("py_compile", "offline",
              [sys.executable, "-c",
               "import compileall,sys;"
               "sys.exit(0 if compileall.compile_dir(r'%s', quiet=2) else 1)" % HERE]),
        Check("vocab_integrity", "offline", _py("verify_vocab.py", "--quiet")),
        # build_vocab reads the author's local ppt-master checkout; Office ships the XSL.
        Check("vocab_sync", "offline", _py("build_vocab.py", "--check"),
              needs=(str(DEFAULT_PPT_MASTER),), note="ppt-master scripts not present"),
        Check("omml_self_test", "offline", _py("latex_to_omml.py", "--self-test"),
              needs=(str(find_xsl() or "MML2OMML.XSL"),), note="Office MML2OMML.XSL not found"),
        Check("palettes", "offline", _py("check_palettes.py")),
        Check("plan_example", "offline",
              _py("verify_plan.py", str(HERE.parent / "assets" / "plan.example.json"))),
        # compose_page is a *legacy* compiler (R-01): it is no longer the
        # authoring path, but it must still parse its own example, and that
        # example now lives under docs/legacy/ because page-specs left the skill.
        Check("blocks_verify", "offline",
              _py("compose_page.py", "--spec",
                  str(ROOT / "docs" / "legacy" / "page-specs" / "p6-kpi.json"),
                  "--verify")),
        Check("template_scan", "offline",
              _py("template_scan.py",
                  *map(str, sorted((HERE.parent / "assets" / "templates").glob("*.pptx"))),
                  "--verdict")),
        Check("lease_single_writer", "offline", _py("test_lease.py")),
        Check("deck_diff", "offline", _py("test_diff_deck.py")),
        # relay, serve() startup and Git review; the real-PowerPoint case skips itself
        Check("collaboration", "offline", _py("test_collaboration.py")),
        Check("review_examples", "offline", _py("make_review_examples.py", "--verify")),
        Check("style_probe", "offline",
              _py("probe_style.py", "--deck",
                  str(HERE.parent / "assets" / "templates"
                      / "ppttemplate-minimal-green-16x9.pptx"))),
        Check("copy_rules", "offline",
              _py("check_copy.py", "--plan",
                  str(HERE / "copy_sample_bad.json"), "--selftest")),
        Check("findings_contract", "offline",
              _py("check_findings.py", "--file",
                  str(HERE / "findings_sample.json"))),
        Check("doc_links", "offline", _py("check_docs.py", "--links-only")),
        Check("doc_counts", "offline", _py("check_docs.py", "--quiet")),
        Check("icon_assets", "offline", _py("check_assets.py", "--quiet")),
        Check("lock_status", "offline", _py("ppt_lockd.py", "status")),
    ]

    # checks that need a built artifact: run only when it exists
    demo = ROOT / "output" / "demo.pptx"
    p08 = ROOT / "output" / "p08_new.pptx"
    if demo.exists():
        checks += [
            Check("deck_demo", "offline", _py("verify_deck.py", str(demo), "--quiet")),
            Check("score_demo", "offline", _py("score_layout.py", str(demo), "--quiet")),
            Check("reconcile_identity", "offline",
                  _py("reconcile_deck.py", str(demo), str(demo))),
            Check("fingerprint", "offline",
                  _py("reconcile_deck.py", str(demo), "--fingerprint")),
        ]
    else:
        checks.append(Check("deck_demo", "offline", [], note="artifact output/demo.pptx missing"))

    if p08.exists():
        plan = ROOT / "work" / "p08" / "plan_from_deck.json"
        args = [str(p08), "--quiet"]
        if plan.exists():
            args += ["--plan", str(plan)]
        checks.append(Check("deck_p08", "offline", _py("verify_deck.py", *args)))
        if plan.exists():
            checks.append(Check("plan_p08", "offline", _py("verify_plan.py", str(plan))))

    checks += [
        Check("native_contract", "com", _py("test_native_contract.py"), env=_com_env()),
        Check("packaged_ops", "com", _py("test_ops.py"), env=_com_env()),
        Check("template_negative", "com", _py("test_template_flow.py"), env=_com_env()),
    ]
    return checks


def office_available() -> tuple[bool, str]:
    """Is a Microsoft PowerPoint installation present?

    Deliberately does **not** call ``Dispatch("PowerPoint.Application")``: when
    WPS Office is running it owns that ProgID, so a Dispatch-based probe reports
    "no Office" on a machine that has a perfectly good PowerPoint. (That false
    negative silently skipped the whole COM group.) Look for the executable the
    way Windows does instead.
    """
    if os.name != "nt":
        return False, "not Windows"
    try:
        import winreg
    except Exception:                        # noqa: BLE001
        return False, "winreg unavailable"

    candidates: list[str] = []
    keys = [
        (winreg.HKEY_LOCAL_MACHINE,
         r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\POWERPNT.EXE"),
        (winreg.HKEY_CURRENT_USER,
         r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\POWERPNT.EXE"),
    ]
    for root, sub in keys:
        try:
            with winreg.OpenKey(root, sub) as k:
                val, _ = winreg.QueryValueEx(k, "")
                if val:
                    candidates.append(str(val).strip('"'))
        except OSError:
            continue

    for path in candidates:
        if "Microsoft Office" in path and Path(path).is_file():
            try:
                import win32com.client  # noqa: F401
            except Exception:                # noqa: BLE001
                return False, "PowerPoint installed but pywin32 is missing"
            return True, path
    if candidates:
        return False, f"POWERPNT.EXE resolves outside Microsoft Office: {candidates[0]!r}"
    return False, ("Microsoft PowerPoint not found in App Paths "
                   "(WPS-only machine?)")


def run(check: Check) -> tuple[str, float, str]:
    import time
    t0 = time.time()
    attempts = 3 if check.group == "com" else 1
    env = dict(os.environ)
    env.update(check.env)                   # 每个检查可以覆盖环境
    if check.group == "com":
        env["ACADECK_RECLAIM"] = "1"        # each COM suite owns the machine
        env["ACADECK_CLOSE_PPT"] = "1"      # 测试必须真的关掉 PowerPoint
    proc = None
    for attempt in range(attempts):
        proc = subprocess.run(check.argv, cwd=str(ROOT), capture_output=True, env=env)
        if proc.returncode == 0:
            break
        text = (proc.stdout or b"").decode("utf-8", "replace") +                (proc.stderr or b"").decode("utf-8", "replace")
        # Two COM suites in a row can trip over a shared PowerPoint instance:
        # one test's teardown kills the server the next one just bound to.
        # Give the ROT time to settle and try once more.
        if attempt + 1 < attempts and ("RPC_S_" in text or "server went away" in text
                                       or "0x800706B" in text):
            time.sleep(4.0)
            continue
        break
    dt = time.time() - t0
    if proc.returncode == 0:
        return "pass", dt, ""
    tail = (proc.stdout or b"")[-1500:].decode("utf-8", "replace")
    err = (proc.stderr or b"")[-800:].decode("utf-8", "replace")
    return "fail", dt, (tail + err).strip()


def main(argv: list[str] | None = None) -> int:
    _force_utf8_stdout()
    ap = argparse.ArgumentParser(description="Run every skill check.")
    ap.add_argument("--group", choices=["all", "offline", "com"], default="all")
    ap.add_argument("--require", choices=["com"], action="append", default=[],
                    help="turn an unavailable group from skip into failure")
    ap.add_argument("--json")
    ap.add_argument("--list", action="store_true")
    ap.add_argument("--quiet", action="store_true")
    ap.add_argument("--com-gap", type=float, default=20.0,
                    help="seconds to wait before each COM check (PowerPoint "
                         "singleton needs to settle after a killed instance)")
    args = ap.parse_args(argv)

    checks = build_checks()
    if args.list:
        for c in checks:
            print(f"{c.group:8s} {c.name:22s} {' '.join(c.argv[1:])[:80]}")
        return 0

    if args.group != "all":
        checks = [c for c in checks if c.group == args.group]

    com_ok, com_why = (True, "")
    if any(c.group == "com" for c in checks):
        com_ok, com_why = office_available()

    results = []
    failed = 0
    skipped = 0
    for c in checks:
        if c.group == "com" and not com_ok:
            skipped += 1
            if not args.quiet:
                print(f"SKIP  {c.name:22s} (com group unavailable: {com_why})")
            results.append({"name": c.name, "group": c.group, "status": "skip",
                            "detail": com_why})
            continue
        missing = [n for n in c.needs if not Path(n).exists()]
        if missing and c.argv:
            skipped += 1
            if not args.quiet:
                print(f"SKIP  {c.name:22s} ({c.note or 'missing input'}: {missing[0]})")
            results.append({"name": c.name, "group": c.group, "status": "skip",
                            "detail": f"missing {missing}"})
            continue
        if not c.argv:
            skipped += 1
            if not args.quiet:
                print(f"SKIP  {c.name:22s} ({c.note or 'no command'})")
            results.append({"name": c.name, "group": c.group, "status": "skip",
                            "detail": c.note})
            continue
        if c.group == "com":
            import time as _t
            # PowerPoint keeps a per-user singleton; after the previous suite
            # force-killed its instance the next launch can die during its first
            # Open (RPC_S_SERVER_UNAVAILABLE). A settle gap makes it reliable.
            _t.sleep(args.com_gap)
        status, dt, detail = run(c)
        if status == "fail":
            failed += 1
            print(f"FAIL  {c.name:22s} {dt:5.1f}s")
            for line in detail.splitlines()[-12:]:
                print(f"        {line}")
        elif not args.quiet:
            print(f"ok    {c.name:22s} {dt:5.1f}s")
        results.append({"name": c.name, "group": c.group, "status": status,
                        "seconds": round(dt, 2), "detail": detail})

    passed = sum(1 for r in results if r["status"] == "pass")
    print(f"\n{passed} passed, {failed} failed, {skipped} skipped")

    if args.json:
        Path(args.json).write_text(json.dumps(
            {"results": results, "passed": passed, "failed": failed,
             "skipped": skipped, "office": com_why or "available"},
            ensure_ascii=False, indent=2), encoding="utf-8")
        print(f"json: {args.json}")

    if failed:
        return 1
    if "com" in args.require and not com_ok:
        print(f"ERROR: --require com but it is unavailable: {com_why}", file=sys.stderr)
        return 2
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
