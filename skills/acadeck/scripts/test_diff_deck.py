#!/usr/bin/env python
"""Regression for the S6.5 read-back: snapshot -> diff -> map onto plan.json.

Offline, no PowerPoint, no COM.

Why this test exists
--------------------
The diff protocol was prose for a whole iteration with zero implementation
(``docs/12-repair-plan.md`` R-13). Prose does not fail loudly when it rots, so
the three steps now have an executable contract:

1. ``snapshot_deck.py`` reads a real package and records every element;
2. ``diff_deck.py`` reports **which element, on which page, from what to what**
   -- and says how it paired them (id / name / position);
3. ``diff_to_plan.py`` maps that onto logical pages and flags stale claims
   without touching ``plan.json``.

The fixture (``diff_sample.json`` + ``diff_fixture.py``) builds a two-page deck
and its human-edited twin: page 1's title is rewritten, page 2's picture is
nudged 40/-18 pt. The test asserts exactly those two edits, on those pages.

Exit codes: 0 all passed, 1 failure.
"""
from __future__ import annotations

import hashlib
import json
import re
import subprocess
import sys
import tempfile
from pathlib import Path

HERE = Path(__file__).resolve().parent
SPEC = HERE / "diff_sample.json"
PLAN = HERE / "plan_diff_sample.json"

passed = 0
failed: list[str] = []


def check(name: str, cond: bool, detail: str = "") -> None:
    global passed
    if cond:
        passed += 1
        print(f"  ok   {name}")
    else:
        failed.append(name)
        print(f"  FAIL {name}  {detail}")


def force_utf8() -> None:
    for stream in (sys.stdout, sys.stderr):
        enc = (getattr(stream, "encoding", "") or "").lower().replace("-", "")
        if enc != "utf8":
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")  # type: ignore[union-attr]
            except (AttributeError, ValueError):
                pass


def run(*argv: str) -> subprocess.CompletedProcess:
    return subprocess.run([sys.executable, *argv], capture_output=True, cwd=str(HERE.parents[2]))


def out(proc: subprocess.CompletedProcess) -> str:
    return (proc.stdout or b"").decode("utf-8", "replace") + \
           (proc.stderr or b"").decode("utf-8", "replace")


def sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def snapshot(deck: Path, dest: Path) -> dict:
    proc = run(str(HERE / "snapshot_deck.py"), "--deck", str(deck), "--out", str(dest), "--quiet")
    assert proc.returncode == 0, out(proc)
    return json.loads(dest.read_text(encoding="utf-8"))


def diff(old: Path, new: Path, tmp: Path, tag: str = "") -> tuple[int, dict, str]:
    json_out = tmp / f"diff{tag}.json"
    md_out = tmp / f"diff{tag}.md"
    proc = run(str(HERE / "diff_deck.py"), "--old", str(old), "--new", str(new),
               "--json", str(json_out), "--md", str(md_out), "--quiet")
    data = json.loads(json_out.read_text(encoding="utf-8")) if json_out.exists() else {}
    md = md_out.read_text(encoding="utf-8") if md_out.exists() else ""
    return proc.returncode, data, md


def main() -> int:
    force_utf8()
    print("S6.5 diff regression (offline)")
    if not SPEC.is_file():
        print(f"ERROR: fixture spec missing: {SPEC}", file=sys.stderr)
        return 2
    spec = json.loads(SPEC.read_text(encoding="utf-8"))
    expect = spec["expect"]

    with tempfile.TemporaryDirectory(prefix="acadeck-diff-") as tmpdir:
        tmp = Path(tmpdir)

        # 1. the fixture: two decks, produced from XML alone ---------------------
        proc = run(str(HERE / "diff_fixture.py"), "--spec", str(SPEC),
                   "--out-dir", str(tmp), "--quiet")
        check("fixture builds two decks offline", proc.returncode == 0, out(proc))
        before_deck, after_deck = tmp / "before.pptx", tmp / "after.pptx"
        check("both fixture decks exist and are non-empty",
              before_deck.is_file() and after_deck.is_file()
              and before_deck.stat().st_size > 5000 and after_deck.stat().st_size > 5000)
        check("the two decks really differ (the human edit landed)",
              sha256(before_deck) != sha256(after_deck))
        sha_before_deck, sha_after_deck = sha256(before_deck), sha256(after_deck)

        try:                                    # independent reader, when available
            from pptx import Presentation
            got = [(len(Presentation(str(p)).slides), [sh.name for sh in Presentation(str(p)).slides[0].shapes])
                   for p in (before_deck, after_deck)]
            check("fixture decks are readable by python-pptx (2 slides, named shapes)",
                  all(n == 2 for n, _ in got) and all("#s1-title" in names for _, names in got),
                  str(got))
        except ImportError:
            print("  skip python-pptx cross-check (not installed)")

        # 2. snapshot ------------------------------------------------------------
        snap_before = snapshot(before_deck, tmp / "before.json")
        snap_after = snapshot(after_deck, tmp / "after.json")
        check("snapshot records pages / canvas / file hash",
              snap_before["slide_count"] == 2 and tuple(snap_before["canvas_pt"]) == (959.98, 540.0)
              and len(snap_before["deck"]["sha256"]) == 64)
        first = snap_before["slides"][0]["elements"][0]
        check("element record has every documented field",
              all(k in first for k in ("page", "shape_id", "name", "kind", "bbox", "text",
                                       "text_hash", "style_hash", "is_placeholder", "is_title")),
              str(sorted(first)))
        check("text/style fingerprints are sha1 (no salted hash())",
              len(first["text_hash"]) == 40 and len(first["style_hash"]) == 40)
        title = next(e for e in snap_after["slides"][0]["elements"] if e["name"] == "#s1-title")
        check("title placeholder is marked is_placeholder + is_title",
              title["is_placeholder"] is True and title["is_title"] is True)
        check("bbox is points, not EMU", title["bbox"] == [60.0, 54.0, 620.0, 70.0], str(title["bbox"]))

        # 3. diff ----------------------------------------------------------------
        code, data, md = diff(tmp / "before.json", tmp / "after.json", tmp)
        check("diff exits 0 when there are differences (tool, not gate)", code == 0, str(code))
        exp_changed = expect["base"]["changed"][0]
        check("changed: exactly one element, and nothing added or removed",
              len(data.get("changed", [])) == 1 and not data.get("added") and not data.get("removed"),
              json.dumps({k: len(data.get(k, [])) for k in ("changed", "added", "removed")}))
        ch = (data.get("changed") or [{}])[0]
        text_change = next((c for c in ch.get("changes", []) if c["field"] == "text"), {})
        check("changed: right page, name and pairing method",
              ch.get("page") == exp_changed["page"] and ch.get("name") == exp_changed["name"]
              and ch.get("pair_method") == exp_changed["pair_method"],
              json.dumps({k: ch.get(k) for k in ("page", "name", "pair_method")}, ensure_ascii=False))
        check("changed: from -> to text is reported verbatim",
              text_change.get("from_full") == exp_changed["from"]
              and text_change.get("to_full") == exp_changed["to"],
              json.dumps(text_change, ensure_ascii=False)[:200])

        exp_moved = expect["base"]["moved"][0]
        mv = (data.get("moved") or [{}])[0]
        check("moved: right page, name and pairing method",
              len(data.get("moved", [])) == 1 and mv.get("page") == exp_moved["page"]
              and mv.get("name") == exp_moved["name"]
              and mv.get("pair_method") == exp_moved["pair_method"],
              json.dumps({k: mv.get(k) for k in ("page", "name", "pair_method")}, ensure_ascii=False))
        check("moved: delta and from/to bbox in pt",
              [mv.get("dx_pt"), mv.get("dy_pt"), mv.get("dw_pt"), mv.get("dh_pt")]
              == [exp_moved["dx_pt"], exp_moved["dy_pt"], exp_moved["dw_pt"], exp_moved["dh_pt"]]
              and mv.get("from_bbox") == [60.0, 90.0, 300.0, 180.0]
              and mv.get("to_bbox") == [100.0, 72.0, 300.0, 180.0],
              json.dumps({k: mv.get(k) for k in ("dx_pt", "dy_pt", "from_bbox", "to_bbox")}))

        pages = {p["page"]: p for p in data.get("pages", [])}
        check("page summary: which pages changed and how many elements",
              pages.get(1, {}).get("changed") == 1 and pages.get(2, {}).get("moved") == 1
              and data["summary"]["changed_pages"] == expect["base"]["changed_pages"]
              and pages.get(2, {}).get("unchanged") is False,
              json.dumps(data.get("summary", {}), ensure_ascii=False)[:200])
        check("diff.md is written and names the page and the new text",
              f"现第 1 页" in md and exp_changed["to"] in md and "fig-rig" in md,
              md[:200])

        # 4. pairing rules on real data -----------------------------------------
        for variant in ("renumbered", "renamed"):
            want = expect[variant]["pair_method"]
            proc = run(str(HERE / "diff_fixture.py"), "--spec", str(SPEC),
                       "--out-dir", str(tmp), "--variant", variant, "--quiet")
            check(f"fixture variant {variant} builds", proc.returncode == 0, out(proc))
            deck = tmp / f"after_{variant}.pptx"
            snap = snapshot(deck, tmp / f"after_{variant}.json")
            code, vdata, _ = diff(tmp / "before.json", tmp / f"after_{variant}.json", tmp,
                                  tag=f"_{variant}")
            methods = {e["pair_method"] for e in vdata.get("moved", []) + vdata.get("changed", [])}
            check(f"{variant}: paired {want} only (no add/delete noise)",
                  methods == {want} and not vdata.get("added") and not vdata.get("removed"),
                  f"methods={methods} added={len(vdata.get('added', []))} "
                  f"removed={len(vdata.get('removed', []))}")
            check(f"{variant}: the two edits are still found",
                  any(e["page"] == 1 and e["name"].endswith("#s1-title") for e in vdata["changed"])
                  and any(m["page"] == 2 and m["name"].endswith("fig-rig")
                          and m["dx_pt"] == 40.0 for m in vdata["moved"]),
                  json.dumps(vdata.get("summary", {}), ensure_ascii=False)[:200])
            check(f"{variant}: snapshot of the edited deck is valid",
                  snap["slide_count"] == 2)

        # 5. no differences, and the read-only promise ---------------------------
        code, same, _ = diff(tmp / "before.json", tmp / "before.json", tmp, tag="_same")
        check("identical snapshots: no differences, still exit 0",
              code == 0 and same["summary"]["identical"] is True
              and not any(same[k] for k in ("added", "removed", "moved", "changed")))
        check("decks were never modified (snapshot/diff are read-only)",
              sha256(before_deck) == sha_before_deck and sha256(after_deck) == sha_after_deck)

        # 6. exit code 2 on missing input ----------------------------------------
        proc = run(str(HERE / "diff_deck.py"), "--old", str(tmp / "nope.json"),
                   "--new", str(tmp / "after.json"), "--quiet")
        check("diff: missing snapshot -> exit 2", proc.returncode == 2, str(proc.returncode))
        proc = run(str(HERE / "snapshot_deck.py"), "--deck", str(tmp / "nope.pptx"),
                   "--out", str(tmp / "x.json"), "--quiet")
        check("snapshot: missing deck -> exit 2", proc.returncode == 2, str(proc.returncode))
        proc = run(str(HERE / "diff_deck.py"), "--old", str(SPEC),
                   "--new", str(tmp / "after.json"), "--quiet")
        check("diff: a JSON that is not a snapshot -> exit 2", proc.returncode == 2, str(proc.returncode))

        # 7. diff -> plan advice (never writes the plan) -------------------------
        plan_sha_before = sha256(PLAN)
        to_plan = tmp / "to_plan.json"
        proc = run(str(HERE / "diff_to_plan.py"), "--diff", str(tmp / "diff.json"),
                   "--plan", str(PLAN), "--json", str(to_plan), "--md", str(tmp / "to_plan.md"),
                   "--quiet")
        check("diff_to_plan exits 0 on a mapped diff", proc.returncode == 0, out(proc))
        mapped = json.loads(to_plan.read_text(encoding="utf-8")) if to_plan.exists() else {}
        by_id = {p["id"]: p for p in mapped.get("pages", [])}
        check("mapped to the logical page that owns the edited slide",
              by_id.get("L1", {}).get("physical_page") == 1, json.dumps(mapped)[:200])
        check("the changed title flags the claim as possibly stale",
              by_id.get("L1", {}).get("claim_at_risk") is True
              and any("标题" in r for r in by_id.get("L1", {}).get("claim_reasons", [])),
              json.dumps(by_id.get("L1", {}).get("claim_reasons", []), ensure_ascii=False))
        check("text advice says which plan field to change",
              any(a["kind"] == "text" and "text" in a["suggest"]
                  for a in by_id.get("L1", {}).get("actions", [])))
        check("moved picture maps to a bbox advice with the measured box",
              any(a["kind"] == "bbox" and a["deck"] == [100.0, 72.0, 300.0, 180.0]
                  for a in by_id.get("L2", {}).get("actions", [])),
              json.dumps(by_id.get("L2", {}).get("actions", []), ensure_ascii=False)[:200])
        check("plan.json was NOT modified by the mapping",
              sha256(PLAN) == plan_sha_before and mapped.get("plan_file", {}).get("written") is False)
        proc = run(str(HERE / "diff_to_plan.py"), "--diff", str(tmp / "diff.json"),
                   "--plan", str(tmp / "nope.json"), "--quiet")
        check("diff_to_plan: missing plan -> exit 2", proc.returncode == 2, str(proc.returncode))

    # 8. shapes a hand-edited deck really produces ---------------------------
    sys.path.insert(0, str(HERE))
    import diff_deck as dd                                       # noqa: E402

    def snap(pages: list[list[dict]]) -> dict:
        return {"schema": "acadeck.deck-snapshot/1", "canvas_pt": [960.0, 540.0],
                "slide_count": len(pages), "deck": {"path": "x", "sha256": "0" * 64},
                "slides": [{"page": i + 1, "elements": els} for i, els in enumerate(pages)]}

    def el(shape_id, name, box=None, text="", kind="sp") -> dict:
        style = {"size_pt": 18.0, "bold": None, "italic": None, "color": None,
                 "fill": "inherit", "line_pt": None, "line_color": None}
        return {"page": 1, "shape_id": shape_id, "name": name, "kind": kind, "bbox": box,
                "text": text,
                "text_hash": hashlib.sha1(re.sub(r"\s+", " ", text).strip().encode()).hexdigest(),
                "style": style,
                "style_hash": hashlib.sha1(json.dumps(style, sort_keys=True).encode()).hexdigest(),
                "is_placeholder": box is None, "is_title": False, "z": 0}

    r = dd.diff_snapshots(snap([[el(2, "ph", box=None, text="旧")]]),
                          snap([[el(2, "ph", box=None, text="新")]]))
    check("geometry inherited from the layout: text change found, no phantom move",
          len(r["changed"]) == 1 and not r["moved"])

    r = dd.diff_snapshots(snap([[el(2, "far", box=[0, 0, 100, 50])]]),
                          snap([[el(9, "other", box=[800, 400, 100, 50])]]))
    check("dragged off beyond the pairing cap: reported as removed + added, not paired",
          len(r["added"]) == 1 and len(r["removed"]) == 1 and not r["moved"]
          and r["removed"][0]["page_new"] == 1)

    r = dd.diff_snapshots(snap([[el(2, "one", box=[0, 0, 10, 10], text="p1")]]),
                          snap([[el(2, "one", box=[0, 0, 10, 10], text="p1")],
                                [el(3, "two", box=[0, 0, 10, 10], text="p2")]]))
    check("a whole page added: reported as slides_added, not as edits to page 1",
          r["pairing"]["slides_added"] == [2] and r["pages"][0]["unchanged"] is True
          and [(a["name"], a["page"]) for a in r["added"]] == [("two", 2)])

    r = dd.diff_snapshots(snap([[el(2, "dup", box=[0, 0, 10, 10]), el(3, "dup", box=[100, 100, 10, 10])]]),
                          snap([[el(7, "dup", box=[0, 0, 10, 10]), el(8, "dup", box=[300, 300, 10, 10])]]))
    check("duplicate names on one page: every shape still paired, nothing lost",
          not r["added"] and not r["removed"] and r["summary"]["pairing"]["by_name"] == 2
          and [m["dx_pt"] for m in r["moved"]] == [200.0])

    p1 = [el(2, "#s1-title", box=[0, 0, 10, 10], text="封面标题"),
          el(3, "#s1-sub", box=[0, 20, 10, 10], text="物理学院")]
    p2 = [el(4, "#s2-claim", box=[0, 0, 10, 10], text="条纹间距与段长成反比"),
          el(5, "fig-rig", box=[0, 20, 10, 10])]
    r = dd.diff_snapshots(snap([p1, p2]), snap([p2, p1]))
    check("page order swap is paired by similarity, not read as delete + create",
          not r["added"] and not r["removed"]
          and [p.get("from_page") for p in r["pages"]] == [2, 1],
          json.dumps({k: r[k] for k in ("summary",)}, ensure_ascii=False)[:200])

    print(f"\n{passed} passed, {len(failed)} failed")
    for f in failed:
        print(f"  - {f}")
    return 0 if not failed else 1


if __name__ == "__main__":
    raise SystemExit(main())
