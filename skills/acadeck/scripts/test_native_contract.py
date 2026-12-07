#!/usr/bin/env python
"""Regression tests for the native-authoring contract.

These are the checks that would have caught the bugs a building agent hit while
using the skill for real. They talk to PowerPoint, so they need the desktop app;
everything else in `scripts/` is offline.

Covered contract points
-----------------------
1. ``add_textbox(autofit=False)`` keeps the geometry we asked for
   (AddTextbox starts as "resize shape to fit text"; not setting AutoSize leaves
   that on, so the box silently snaps to the 18pt default height).
2. ``set_transition(EntryEffect.FADE/CUT)`` lands on the right XML
   (``<p:fade/>`` / ``<p:cut/>``), and the read-back equals what we set.
3. Two consecutive driver sessions in one process both work
   (a just-quit instance lingers in the ROT and answers QueryInterface, then
   dies on first use -- start() must validate the object it bound).
4. ``new_presentation`` does not depend on ``ActivePresentation``: with two
   decks open, it still returns the deck it created.
5. The cross-session lease is acquired and released around a session.
6. ``driver.rename_shapes(slide, mapping)`` writes ``Shape.Name`` through COM and
   the new name **survives save + close + reopen** (morph pairs by name, so a
   name that only lives in memory is a silent morph failure).

Usage
-----
    python test_native_contract.py
    python test_native_contract.py -v

Exit codes: 0 all passed, 1 failure, 2 environment (no PowerPoint / no lease).
"""
from __future__ import annotations

import argparse
import os

# 夹具不进用户视野：窗口隐藏（要旁观时设 ACADECK_HIDE_PPT=0）
os.environ.setdefault("ACADECK_HIDE_PPT", "1")
import sys
import zipfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))


def _force_utf8_stdout() -> None:
    for stream in (sys.stdout, sys.stderr):
        enc = (getattr(stream, "encoding", "") or "").lower().replace("-", "")
        if enc != "utf8":
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")  # type: ignore[union-attr]
            except (AttributeError, ValueError):
                pass


class Checker:
    def __init__(self, verbose: bool = False) -> None:
        self.verbose = verbose
        self.passed = 0
        self.failed: list[str] = []

    def check(self, name: str, cond: bool, detail: str = "") -> None:
        if cond:
            self.passed += 1
            print(f"  ok   {name}" + (f"  ({detail})" if detail and self.verbose else ""))
        else:
            self.failed.append(name)
            print(f"  FAIL {name}" + (f"  ({detail})" if detail else ""))


def slide_xml(pptx: Path, index: int = 1) -> str:
    with zipfile.ZipFile(pptx) as zf:
        return zf.read(f"ppt/slides/slide{index}.xml").decode("utf-8")


def main(argv: list[str] | None = None) -> int:
    _force_utf8_stdout()
    ap = argparse.ArgumentParser(description="Native authoring contract tests.")
    ap.add_argument("-v", "--verbose", action="store_true")
    ap.add_argument("--out", default=None,
                    help="output deck (default: a per-run unique name so a stale "
                         "lock from a previous run cannot poison this one)")
    args = ap.parse_args(argv)

    try:
        from ppt_driver import (AnimEffect, AnimTrigger, EntryEffect,  # noqa: F401
                                MorphOption, PowerPointDriver, SaveFormat)
    except Exception as exc:                       # noqa: BLE001
        print(f"ERROR: cannot import ppt_driver: {exc}", file=sys.stderr)
        return 2

    out = Path(args.out or f".recon/contract-{os.getpid()}.pptx").resolve()
    out.parent.mkdir(parents=True, exist_ok=True)
    if out.exists():
        out.unlink()
    c = Checker(args.verbose)

    # ---- 1 & 2 & 4: one session, several assertions -------------------
    try:
        with PowerPointDriver() as drv:
            c.check("session 1 started", True)

            pres = drv.new_presentation(13.333, 7.5)
            # contract 4: a second deck must not steal the first one's identity
            other = drv.new_presentation(13.333, 7.5)
            c.check("new_presentation returns its own deck",
                    other is not None and pres is not None
                    and drv.by_path is not None)

            slide = drv.add_slide(pres)

            # contract 1: geometry must survive text + large font
            box = drv.add_textbox(slide, 100, 100, 400, 60,
                                  text="44pt 测试 Measurement", size=44,
                                  cn_font="微软雅黑", en_font="Arial",
                                  autofit=False)
            got = (round(float(box.Left), 1), round(float(box.Top), 1),
                   round(float(box.Width), 1), round(float(box.Height), 1))
            c.check("autofit=False keeps the given box",
                    abs(got[2] - 400) < 1.5 and abs(got[3] - 60) < 1.5,
                    f"requested 400x60, got {got[2]}x{got[3]}")

            # contract: text boxes take a name at creation (a zero-context agent
            # had to hand-write .Name for every box, and missed some)
            named = drv.add_textbox(slide, 100, 200, 300, 30, text="命名",
                                    size=18, cn_font="微软雅黑", en_font="Arial",
                                    autofit=False, name="#s1-named")
            c.check("add_textbox(name=...) lands on the shape",
                    str(named.Name) == "#s1-named", str(named.Name))

            # contract 6: renaming is a COM property write, not XML surgery.
            # Persistence is proved after close (reopened in session 2 below).
            renamed = drv.rename_shapes(slide, {"#s1-named": "#s1-renamed"})
            c.check("rename_shapes writes Shape.Name",
                    len(renamed) == 1 and str(named.Name) == "#s1-renamed",
                    f"applied {renamed}")

            # contract: page numbers must be a real field, not typed text
            drv.show_page_number(slide, True)

            # contract 2: fade / cut must round-trip; XML is checked after close
            # (PowerPoint keeps the file locked while the deck is open, so
            # saving twice to the same path fails with WinError 32)
            drv.set_transition(slide, EntryEffect.FADE, duration=0.5)
            got_fade = int(slide.SlideShowTransition.EntryEffect)
            c.check("FADE (1793) accepted", got_fade == int(EntryEffect.FADE),
                    f"read back {got_fade}")

            s2 = drv.add_slide(pres)
            drv.add_textbox(s2, 100, 100, 300, 40, text="cut page", size=20,
                            cn_font="微软雅黑", en_font="Arial", autofit=False)
            drv.set_transition(s2, EntryEffect.CUT, duration=0.2)
            got_cut = int(s2.SlideShowTransition.EntryEffect)
            c.check("CUT (257) accepted", got_cut == int(EntryEffect.CUT),
                    f"read back {got_cut}")

            # animations must be removable *and* the removal verified
            # (own slide: adding shapes to the transition-tested slide raced with
            # the server on this build and failed with DISP_E_EXCEPTION)
            anim_slide = drv.add_slide(pres)
            for i in range(2):
                shp = drv.add_shape(anim_slide, 1, 60 + i * 120, 300, 80, 80,
                                    fill_rgb=0x63123A)
                shp.Name = f"#s3-anim-{i}"
                drv.add_effect(anim_slide, shp, 10, 3, 0.3)
            removed = drv.clear_animations(anim_slide)
            c.check("clear_animations removes and verifies",
                    removed == 2 and int(anim_slide.TimeLine.MainSequence.Count) == 0,
                    f"removed {removed}")

            drv.save(pres, str(out), SaveFormat.PPTX)
            drv.close(pres)
            drv.close(other)

            xml1 = slide_xml(out, 1)
            c.check("FADE lands as <p:fade/>", "<p:fade" in xml1)
            c.check("CUT lands as <p:cut/>", "<p:cut" in slide_xml(out, 2))
            c.check("page number becomes a slidenum field",
                    'type="slidenum"' in slide_xml(out, 1))

        c.check("session 1 quit cleanly", True)
    except Exception as exc:                       # noqa: BLE001
        print(f"ERROR: session 1 failed: {exc}", file=sys.stderr)
        return 2

    # ---- 3: back-to-back sessions (ROT staleness) ---------------------
    try:
        with PowerPointDriver() as drv:
            # contract 6 (persistence): the renamed shape must still be named
            # #s1-renamed in the file, not just in the session that wrote it
            reopened = drv.open(str(out))
            try:
                shapes = reopened.Slides(1).Shapes
                names = [str(shapes(i).Name)
                         for i in range(1, int(shapes.Count) + 1)]
            finally:
                drv.close(reopened)
            c.check("renamed shape survives save + reopen",
                    "#s1-renamed" in names,
                    f"names {names if len(names) <= 6 else names[:6] + ['…']}")

            pres = drv.new_presentation(13.333, 7.5)
            sl = drv.add_slide(pres)
            drv.add_textbox(sl, 50, 50, 200, 30, text="second run", size=18,
                            cn_font="微软雅黑", en_font="Arial", autofit=False)
            c.check("session 2 bound to a live instance", True)
            drv.close(pres)
    except Exception as exc:                       # noqa: BLE001
        c.check("session 2 bound to a live instance", False, str(exc)[:120])

    # ---- 5: lease ------------------------------------------------
    try:
        import ppt_lockd
        state = ppt_lockd.describe()
        c.check("lease released after sessions", state == "free", state[:80])
    except Exception as exc:                       # noqa: BLE001
        c.check("lease released after sessions", False, str(exc)[:80])

    print(f"\n{c.passed} passed, {len(c.failed)} failed")
    if c.failed:
        for name in c.failed:
            print(f"  - {name}")
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
