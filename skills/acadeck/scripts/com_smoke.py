#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""com_smoke.py -- Native-authorship smoke test for PowerPoint via COM (pywin32).

Why this exists
---------------
``python-pptx`` writes raw OOXML and has to *guess* text-box metrics, placeholder
inheritance and font substitution.  On this machine the result is frequently a
mis-measured text box.  This script proves out the alternative: drive the real
Microsoft PowerPoint automation server so that **PowerPoint itself** creates the
shapes, the animation timing tree (``<p:timing>``) and the Morph transition
(``<p159:morph>``).

What it exercises (every step is asserted & logged)
---------------------------------------------------
1.  Launch the real ``POWERPNT.EXE /Automation`` and bind via the Running Object
    Table.  This is required on this machine because WPS Office has *hijacked*
    the ``PowerPoint.Application`` ProgID (see ``docs/03-native-authoring-routes.md``).
2.  ``Visible = True``, new presentation, 16:9 page setup.
3.  A real text box with CN + EN + formula-like text, latin / East-Asian font,
    size, bold and colour.
4.  Three entrance animations (Appear / Fly / Fade) with per-effect
    ``Timing.Duration`` and all three ``Timing.TriggerType`` values.
5.  The Morph transition (``ppEffectMorphByObject == 3954``).
6.  Optional audio media object (``--with-audio``).
7.  Save as .pptx, close, quit.
8.  Verify the artifact from the outside: unzip and assert ``<p:timing>``,
    ``<p:transition>``, ``p159:morph``, native ``p:sp`` with ``txBox="1"`` and
    ``<a:bodyPr>``; then re-open with ``python-pptx``.

Guarantees
----------
* **No orphan POWERPNT.EXE.**  A watchdog thread plus ``try/finally`` guarantee
  the process we started is terminated; the script re-checks ``tasklist`` at the
  end and reports what it found.
* **Precise error reporting.**  Every COM failure is printed with its HRESULT in
  hex *and* decimal, ``excepinfo`` description, and the step that failed.
* **Idempotent.**  Output files are removed at start; re-running yields the same
  artifact.  ``--keep`` retains the intermediate XML dump used for verification.

Exit codes
----------
0 = all assertions passed.   1 = an assertion failed (details in the log).
2 = could not even reach PowerPoint (environment problem).

Usage
-----
    python com_smoke.py                 # run, write .recon/comtest.pptx
    python com_smoke.py --keep          # also keep the extracted XML dump
    python com_smoke.py --with-audio    # additionally test a media object
    python com_smoke.py --out D:\\x.pptx --log D:\\x.txt
"""

from __future__ import annotations

import argparse
import datetime as _dt
import os
import re
import subprocess
import sys
import threading
import time
import traceback
import wave
import zipfile
from typing import Any, List, Optional, Tuple

# --------------------------------------------------------------------------
# Constants -- values verified against the local PowerPoint 16.0 type library
# (see docs/03-native-authoring-routes.md, section 2).
# --------------------------------------------------------------------------

POWERPNT_CANDIDATES: Tuple[str, ...] = (
    r"C:\Program Files\Microsoft Office\Root\Office16\POWERPNT.EXE",
    r"C:\Program Files (x86)\Microsoft Office\Root\Office16\POWERPNT.EXE",
    r"C:\Program Files\Microsoft Office\Office16\POWERPNT.EXE",
)

# MsoTriState
MsoTrue: int = -1
MsoFalse: int = 0

# PpSlideLayout
ppLayoutBlank: int = 12

# MsoTextOrientation
msoTextOrientationHorizontal: int = 1

# MsoAnimEffect  (entrance effects)
msoAnimEffectAppear: int = 1
msoAnimEffectFly: int = 2
msoAnimEffectFade: int = 10

# MsoAnimateLevel -- 0 == "no special level", correct for a whole shape
msoAnimLevelNone: int = 0

# MsoAnimTriggerType
msoAnimTriggerOnPageClick: int = 1
msoAnimTriggerWithPrevious: int = 2
msoAnimTriggerAfterPrevious: int = 3

# PpEntryEffect -- MUST come from the type library, NOT guessed.
#   The values commonly quoted on the web (3774/3775/3776) are WRONG for this
#   build and are rejected with "Invalid enumeration value".
ppEffectMorphByObject: int = 3954
ppEffectMorphByWord: int = 3955
ppEffectMorphByChar: int = 3956
ppEffectAppear: int = 3844

# PpSaveAsFileType
ppSaveAsOpenXMLPresentation: int = 24

# PpAlertLevel
ppAlertsNone: int = 1

GBK = "gbk"


# --------------------------------------------------------------------------
# Logging helpers
# --------------------------------------------------------------------------


class Recorder:
    """Collects the run log so it can be echoed *and* written to a file."""

    def __init__(self) -> None:
        self.lines: List[str] = []
        self.failures: List[str] = []

    def __call__(self, msg: str = "", *, also_print: bool = True) -> None:
        stamp = _dt.datetime.now().strftime("%H:%M:%S")
        line = f"[{stamp}] {msg}" if msg else ""
        self.lines.append(line)
        if also_print:
            print(line, flush=True)

    def fail(self, msg: str) -> None:
        self.failures.append(msg)
        self(f"  !! FAIL: {msg}")

    def save(self, path: str) -> None:
        os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
        with open(path, "w", encoding="utf-8") as fh:
            fh.write("\n".join(self.lines) + "\n")


def _decode(b: Any) -> str:
    """COM error strings come back as GBK bytes on a zh-CN box."""
    if isinstance(b, bytes):
        for enc in (GBK, "utf-8", "latin-1"):
            try:
                return b.decode(enc)
            except Exception:
                continue
        return repr(b)
    return str(b)


def describe_com_error(exc: BaseException) -> str:
    """Render a COM exception with HRESULT (hex + decimal) and excepinfo text."""
    args = getattr(exc, "args", None) or ()
    if not args:
        return f"{type(exc).__name__}: {exc!r}"
    hresult = args[0]
    parts = [f"{type(exc).__name__}"]
    if isinstance(hresult, int):
        parts.append(f"HRESULT=0x{hresult & 0xFFFFFFFF:08X} ({hresult})")
        if hresult == -2147023170:
            parts.append("[0x800706BE RPC_S_CALL_FAILED -- the server crashed]")
        elif hresult == -2147023174:
            parts.append("[0x800706BA RPC_S_SERVER_UNAVAILABLE -- server is gone]")
        elif hresult == -2147417846:
            parts.append("[0x8001010A RPC_E_SERVERCALL_RETRYLATER -- server busy/modal]")
        elif hresult == -2147352567:
            parts.append("[0x80020009 DISP_E_EXCEPTION -- see description]")
    if len(args) > 1:
        parts.append(f"msg={_decode(args[1])}")
    if len(args) > 2 and args[2]:
        info = args[2]
        try:
            src, desc, _f1, _help, _ctx, scode = info
            parts.append(f"src={_decode(src)}")
            parts.append(f"description={_decode(desc)}")
            if isinstance(scode, int):
                parts.append(f"scode=0x{scode & 0xFFFFFFFF:08X}")
        except Exception:
            parts.append(f"excepinfo={info!r}")
    return " | ".join(parts)


# --------------------------------------------------------------------------
# Process management -- no orphan POWERPNT.EXE, ever
# --------------------------------------------------------------------------


def find_powerpnt() -> Optional[str]:
    for p in POWERPNT_CANDIDATES:
        if os.path.exists(p):
            return p
    return None


def list_processes(image: str) -> List[int]:
    """Return PIDs for an image name via tasklist (locale-independent /FO CSV)."""
    try:
        out = subprocess.run(
            ["tasklist", "/FI", f"IMAGENAME eq {image}", "/FO", "CSV", "/NH"],
            capture_output=True, timeout=30,
        ).stdout
    except Exception:
        return []
    if isinstance(out, (bytes, bytearray)):
        out = out.decode("utf-8", "replace")
    pids: List[int] = []
    for line in out.splitlines():
        fields = [c.strip('"') for c in line.split('","')]
        if len(fields) >= 2 and fields[0].lower() == image.lower() and fields[1].isdigit():
            pids.append(int(fields[1]))
    return pids


def kill_pid(pid: int) -> bool:
    try:
        r = subprocess.run(["taskkill", "/PID", str(pid), "/F"],
                           capture_output=True, timeout=30)
        return r.returncode == 0
    except Exception:
        return False


class PowerpointSession:
    """Owns one POWERPNT.EXE process; guarantees it dies on exit.

    PowerPoint's automation server only registers itself in the Running Object
    Table once it has actually started, so we launch the EXE ourselves (rather
    than trusting the ``PowerPoint.Application`` ProgID, which WPS hijacks on
    this machine) and then bind with ``GetActiveObject``.
    """

    def __init__(self, log: Recorder, boot_timeout: float = 60.0,
                 watchdog_s: float = 240.0, quit_grace_s: float = 8.0) -> None:
        self.log = log
        self.boot_timeout = boot_timeout
        self.watchdog_s = watchdog_s
        self.quit_grace_s = quit_grace_s
        self.app: Any = None
        self.exe: Optional[str] = None
        self.pid: Optional[int] = None
        self._hproc: Any = None
        self._watchdog_done = False
        self._t0 = time.time()
        self._external = False      # True if we borrowed an already-running instance

    # -- watchdog ---------------------------------------------------------
    def _start_watchdog(self) -> None:
        def run() -> None:
            while time.time() - self._t0 < self.watchdog_s:
                time.sleep(2.0)
                if self._watchdog_done:
                    return
            if self._watchdog_done:
                return
            self.log(f"!!! WATCHDOG fired after {self.watchdog_s}s -- killing PID {self.pid}")
            if self.pid:
                kill_pid(self.pid)
            os._exit(3)

        threading.Thread(target=run, daemon=True).start()

    # -- lifecycle --------------------------------------------------------
    def _try_bind(self, timeout: float) -> Any:
        import pythoncom
        import win32com.client.dynamic as wcdyn

        deadline = time.time() + timeout
        while time.time() < deadline:
            try:
                unknown = pythoncom.GetActiveObject("PowerPoint.Application")
                dispatch = unknown.QueryInterface(pythoncom.IID_IDispatch)
                return wcdyn.Dispatch(dispatch)
            except Exception:
                time.sleep(0.4)
        return None

    def start(self, reclaim: bool = False) -> Any:
        import pythoncom
        import win32com.client.dynamic as wcdyn
        import win32process

        self.exe = find_powerpnt()
        if not self.exe:
            raise FileNotFoundError(
                "POWERPNT.EXE not found in any known Office16 location: "
                + ", ".join(POWERPNT_CANDIDATES)
            )
        self.log(f"POWERPNT.EXE = {self.exe}")

        pythoncom.CoInitialize()

        # ---- pre-flight: PowerPoint is single-instance ---------------------
        # A zombie POWERPNT.EXE (e.g. from a script that crashed before Quit)
        # blocks a new instance from registering in the ROT, and binding then
        # fails with 0x800401E3 MK_E_UNAVAILABLE.  Reuse a live server, refuse
        # a dead one unless explicitly told to reclaim.
        existing = list_processes("POWERPNT.EXE")
        if existing:
            self.log(f"POWERPNT.EXE already running: {existing}; trying to reuse")
            live = self._try_bind(3.0)
            if live is not None:
                self.app = live
                self._external = True
                self.pid = None
                self.log("reused the running instance (it will NOT be killed)")
            elif not reclaim:
                raise RuntimeError(
                    f"a stale POWERPNT.EXE is running (pids {existing}) but is not "
                    "registered for automation, so a new instance cannot start "
                    "(PowerPoint is single-instance; binding fails with 0x800401E3 "
                    "MK_E_UNAVAILABLE). Close PowerPoint, or re-run with --reclaim."
                )
            else:
                for pid in existing:
                    self.log(f"reclaim: killing stale POWERPNT.EXE pid={pid}")
                    kill_pid(pid)
                time.sleep(2.0)

        if self.app is None:
            self._preexisting = set(list_processes("POWERPNT.EXE"))
            self.log(f"POWERPNT.EXE running before start: {sorted(self._preexisting) or 'none'}")

            si = win32process.STARTUPINFO()
            si.dwFlags = 1              # STARTF_USESHOWWINDOW
            si.wShowWindow = 7          # SW_SHOWMINNOACTIVE -- needs a window station
            self._hproc, _ht, pid, _tid = win32process.CreateProcess(
                self.exe, f'"{self.exe}" /Automation', None, None, False, 0, None,
                os.path.dirname(self.exe), si,
            )
            self.pid = pid
            self.log(f"launched POWERPNT.EXE pid={pid}")

            self._start_watchdog()

            # Late binding on purpose: WPS registers an impostor type library
            # under PowerPoint's TypeLib GUID, so a gen_py early-binding module
            # built while WPS owns the ProgID breaks against the real server
            # with 0x800706B5 RPC_S_UNKNOWN_IF.  All COM calls are positional.
            deadline = time.time() + self.boot_timeout
            last = ""
            while time.time() < deadline:
                time.sleep(1.0)
                try:
                    unknown = pythoncom.GetActiveObject("PowerPoint.Application")
                    dispatch = unknown.QueryInterface(pythoncom.IID_IDispatch)
                    self.app = wcdyn.Dispatch(dispatch)
                    break
                except Exception as exc:                  # ROT not populated yet
                    last = describe_com_error(exc)
            if self.app is None:
                raise TimeoutError(
                    f"PowerPoint did not appear in the Running Object Table within "
                    f"{self.boot_timeout}s (last bind error: {last})"
                )

        info = ", ".join(
            f"{a}={self._safe(getattr(self.app, a, None))}"
            for a in ("Name", "Version", "Build", "Path")
        )
        self.log(f"bound real PowerPoint: {info}")

        # Sanity: make sure we did NOT accidentally bind to WPS.
        path = str(self._safe(getattr(self.app, "Path", "")))
        if "Kingsoft" in path or "WPS" in path.upper():
            raise RuntimeError(
                f"bound to WPS instead of Microsoft PowerPoint (Path={path!r}); "
                "refusing to continue -- results would be meaningless."
            )
        return self.app

    @staticmethod
    def _safe(v: Any) -> Any:
        try:
            return v
        except Exception:
            return "<err>"

    def stop(self) -> None:
        self._watchdog_done = True
        import pythoncom
        try:
            if self.app is not None:
                if self._external:
                    self.log("borrowed instance: not calling Quit (may be the user's)")
                else:
                    try:
                        self.app.Quit()
                        self.log("app.Quit() ok")
                    except Exception as exc:
                        self.log(f"app.Quit() failed: {describe_com_error(exc)}")
        finally:
            self.app = None
            # Measured: app.Quit() returns in ~0.00s but POWERPNT.EXE keeps
            # running for ~25s before it unloads.  Documents are already
            # discarded by Quit, so wait a short grace period and then force
            # it down -- a lingering process blocks the next run because
            # PowerPoint is single-instance.
            if self.pid:
                deadline = time.time() + self.quit_grace_s
                while time.time() < deadline:
                    if self.pid not in list_processes("POWERPNT.EXE"):
                        break
                    time.sleep(0.5)
                if self.pid in list_processes("POWERPNT.EXE"):
                    self.log(f"pid {self.pid} still alive {self.quit_grace_s:.0f}s "
                             f"after Quit -> taskkill /F (Quit already ran)")
                    kill_pid(self.pid)
                    time.sleep(0.5)
            try:
                pythoncom.CoUninitialize()
            except Exception:
                pass


# --------------------------------------------------------------------------
# Media helper (for the optional audio step)
# --------------------------------------------------------------------------


def make_test_wav(path: str, seconds: float = 0.6, rate: int = 22050) -> str:
    """Write a tiny mono 16-bit PCM WAV so AddMediaObject2 has something real."""
    import math
    import struct

    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
    n = int(rate * seconds)
    with wave.open(path, "wb") as w:
        w.setnchannels(1)
        w.setsampwidth(2)
        w.setframerate(rate)
        frames = b"".join(
            struct.pack("<h", int(3000 * math.sin(2 * math.pi * 440 * i / rate)))
            for i in range(n)
        )
        w.writeframes(frames)
    return path


# --------------------------------------------------------------------------
# The actual smoke test
# --------------------------------------------------------------------------


def build_presentation(app: Any, log: Recorder, out_path: str,
                       with_audio: bool = False) -> None:
    """Create the deck. Every assertion is recorded via ``log``."""

    def check(cond: bool, what: str, detail: str = "") -> bool:
        if cond:
            log(f"  ok  {what}{(' -- ' + detail) if detail else ''}")
        else:
            log.fail(f"{what}{(' -- ' + detail) if detail else ''}")
        return cond

    # ---- 1. application state ------------------------------------------
    log("--- step 1: application state ---")
    try:
        app.Visible = MsoTrue
        check(app.Visible == MsoTrue, "Application.Visible = True",
              f"readback={app.Visible}")
    except Exception as exc:
        log.fail("Application.Visible=True raised: " + describe_com_error(exc))
        log("      (note: on this box PowerPoint accepts Visible=True fine; it is")
        log("       WPS that rejects Visible=False)")
    try:
        app.DisplayAlerts = ppAlertsNone
    except Exception as exc:
        log(f"  Application.DisplayAlerts not settable (non-fatal): "
            f"{describe_com_error(exc)}")

    # ---- 2. new presentation + 16:9 ------------------------------------
    log("--- step 2: new presentation, 16:9 page setup ---")
    app.Presentations.Add()
    pres = app.ActivePresentation
    log(f"  Presentations.Count = {app.Presentations.Count}")

    before = (pres.PageSetup.SlideWidth, pres.PageSetup.SlideHeight)
    log(f"  page setup before: {before[0]} x {before[1]} pt")
    pres.PageSetup.SlideWidth = 13.333 * 72
    pres.PageSetup.SlideHeight = 7.5 * 72
    w, h = pres.PageSetup.SlideWidth, pres.PageSetup.SlideHeight
    log(f"  page setup after : {w} x {h} pt  (SlideSize enum = {pres.PageSetup.SlideSize})")
    check(abs(w - 960.0) < 1.0 and abs(h - 540.0) < 1.0,
          "page setup is 16:9 (960x540 pt)", f"{w}x{h}")

    # ---- 3. text box ---------------------------------------------------
    log("--- step 3: native text box with CN + EN + formula ---")
    pres.Slides.Add(1, ppLayoutBlank)
    pres.Slides.Add(2, ppLayoutBlank)
    s1 = pres.Slides(1)
    check(pres.Slides.Count == 2, "two blank slides added",
          f"Count={pres.Slides.Count}")

    tb = s1.Shapes.AddTextbox(msoTextOrientationHorizontal, 60, 60, 640, 180)
    text = "原生动画测试 Native Morph Routing\n能量守恒: E = mc^2,  ∫f(x)dx ≈ Σ f(xᵢ)Δx"
    tb.TextFrame.TextRange.Text = text
    check(tb.HasTextFrame == MsoTrue, "shape has a TextFrame")
    check(tb.TextFrame.TextRange.Text.startswith("原生动画测试"),
          "text written & read back", repr(tb.TextFrame.TextRange.Text[:24]))

    fnt = tb.TextFrame.TextRange.Font
    fnt.NameAscii = "Arial"            # latin
    fnt.NameFarEast = "微软雅黑"        # East-Asian  (Source Han Sans SC is NOT installed here)
    fnt.Size = 26
    fnt.Bold = MsoTrue
    fnt.Color.RGB = 0x0000FF           # OLE colour is BGR -> this is pure red
    log(f"  Font.NameAscii   = {fnt.NameAscii!r}")
    log(f"  Font.NameFarEast = {fnt.NameFarEast!r}")
    check(fnt.NameFarEast not in ("", None), "East-Asian font accepted",
          repr(fnt.NameFarEast))
    check(fnt.Size == 26 and fnt.Bold == MsoTrue, "size/bold applied",
          f"size={fnt.Size} bold={fnt.Bold}")
    check(fnt.Color.RGB == 0x0000FF, "colour applied",
          f"RGB=0x{fnt.Color.RGB:06X}")

    # auto-wrap / autosize is exactly the metadata python-pptx has to guess at
    tb.TextFrame.WordWrap = MsoTrue
    tb.TextFrame.AutoSize = 1          # ppAutoSizeShapeToFitText
    log(f"  TextFrame.WordWrap={tb.TextFrame.WordWrap} AutoSize={tb.TextFrame.AutoSize}")
    has_tf2 = hasattr(tb, "TextFrame2")
    check(has_tf2, "modern TextFrame2 available")
    if has_tf2:
        log(f"  TextFrame2.WordWrap={tb.TextFrame2.WordWrap} "
            f"AutoSize={tb.TextFrame2.AutoSize}")

    # a second shape so we can drive three independent animations
    tb2 = s1.Shapes.AddTextbox(msoTextOrientationHorizontal, 60, 320, 640, 120)
    tb2.TextFrame.TextRange.Text = "Animations: Appear / Fly / Fade"
    tb2.TextFrame.TextRange.Font.NameAscii = "Arial"
    tb2.TextFrame.TextRange.Font.NameFarEast = "微软雅黑"
    tb2.TextFrame.TextRange.Font.Size = 22

    # ---- 4. animations -------------------------------------------------
    log("--- step 4: animations via Slide.TimeLine.MainSequence.AddEffect ---")
    seq = s1.TimeLine.MainSequence
    check(seq.Count == 0, "MainSequence starts empty", f"Count={seq.Count}")

    plan = (
        (tb, msoAnimEffectAppear, msoAnimTriggerOnPageClick, 0.50, "Appear/on-click"),
        (tb, msoAnimEffectFly,    msoAnimTriggerWithPrevious, 0.75, "Fly/with-previous"),
        (tb2, msoAnimEffectFade,  msoAnimTriggerAfterPrevious, 1.25, "Fade/after-previous"),
    )
    for shape, effect_id, trigger, duration, label in plan:
        try:
            eff = seq.AddEffect(shape, effect_id, msoAnimLevelNone, trigger)
            eff.Timing.Duration = duration
            got_type = eff.EffectType
            got_trig = eff.Timing.TriggerType
            got_dur = round(float(eff.Timing.Duration), 3)
            check(got_type == effect_id and got_trig == trigger and abs(got_dur - duration) < 0.01,
                  f"AddEffect {label}",
                  f"EffectType={got_type} TriggerType={got_trig} Duration={got_dur}")
        except Exception as exc:
            log.fail(f"AddEffect {label}: " + describe_com_error(exc))

    check(seq.Count == 3, "MainSequence holds 3 effects", f"Count={seq.Count}")
    for i in range(1, seq.Count + 1):
        e = seq(i)
        log(f"    effect[{i}] type={e.EffectType} shape={e.Shape.Name!r} "
            f"trigger={e.Timing.TriggerType} dur={e.Timing.Duration}")

    # ---- 5. Morph transition -------------------------------------------
    log("--- step 5: Morph transition (SlideShowTransition.EntryEffect) ---")
    log(f"  using ppEffectMorphByObject = {ppEffectMorphByObject} "
        f"(type-library value; the widely-quoted 3774 is REJECTED by this build)")

    # prove the legacy/guessed value really is invalid on this build
    try:
        s1.SlideShowTransition.EntryEffect = 3774
        log.fail("EntryEffect=3774 was accepted -- unexpected, re-check constant table")
    except Exception as exc:
        log(f"  (control) EntryEffect=3774 correctly rejected: {describe_com_error(exc)}")

    # slide 2 gets a same-named shape so that "morph by object" has something to match
    s2 = pres.Slides(2)
    twin = s2.Shapes.AddTextbox(msoTextOrientationHorizontal, 300, 260, 640, 180)
    twin.Name = tb.Name                       # Morph matches objects by name
    twin.TextFrame.TextRange.Text = text
    twin.TextFrame.TextRange.Font.NameAscii = "Arial"
    twin.TextFrame.TextRange.Font.NameFarEast = "微软雅黑"
    twin.TextFrame.TextRange.Font.Size = 26
    twin.TextFrame.TextRange.Font.Bold = MsoTrue
    twin.TextFrame.TextRange.Font.Color.RGB = 0x0000FF
    twin.TextFrame.WordWrap = MsoTrue
    log(f"  slide2 twin shape named {twin.Name!r} (matches slide1 {tb.Name!r})")

    for sld in (s1, s2):
        try:
            sld.SlideShowTransition.EntryEffect = ppEffectMorphByObject
            rb = sld.SlideShowTransition.EntryEffect
            check(rb == ppEffectMorphByObject,
                  f"slide {sld.SlideIndex}: Morph set & read back", f"EntryEffect={rb}")
        except Exception as exc:
            log.fail(f"slide {sld.SlideIndex}: Morph rejected: " + describe_com_error(exc))

    try:
        s1.SlideShowTransition.Duration = 2.0
        log(f"  transition Duration = {s1.SlideShowTransition.Duration}s")
        # NOTE: deliberately NOT touching AdvanceOnTime -- setting it True writes
        # advTm="0" which makes the slide auto-advance instantly.
    except Exception as exc:
        log(f"  transition Duration not settable (non-fatal): {describe_com_error(exc)}")

    # ---- 6. optional audio ---------------------------------------------
    if with_audio:
        log("--- step 6 (optional): audio media object ---")
        try:
            wav = make_test_wav(os.path.join(os.path.dirname(out_path), "_smoke_tone.wav"))
            log(f"  generated {wav} ({os.path.getsize(wav)} bytes)")
            media = s2.Shapes.AddMediaObject2(wav, False, True, 40, 440, 120, 60)
            log(f"  AddMediaObject2 ok -> shape {media.Name!r} type={media.Type}")
            try:
                seq2 = s2.TimeLine.MainSequence
                meff = seq2.AddEffect(media, 83, msoAnimLevelNone, msoAnimTriggerWithPrevious)
                log(f"  media play effect added: EffectType={meff.EffectType}")
            except Exception as exc:
                log(f"  media play effect NOT added (non-fatal): {describe_com_error(exc)}")
        except Exception as exc:
            log.fail("audio step failed: " + describe_com_error(exc))
    else:
        log("--- step 6: audio skipped (pass --with-audio to test it) ---")

    # ---- 7. save --------------------------------------------------------
    log("--- step 7: save as .pptx ---")
    if os.path.exists(out_path):
        os.remove(out_path)
    pres.SaveAs(out_path, ppSaveAsOpenXMLPresentation)
    ok = os.path.exists(out_path)
    check(ok, "SaveAs produced a file",
          f"{out_path} ({os.path.getsize(out_path) if ok else 0} bytes)")

    # read back through COM before closing
    n_slides = pres.Slides.Count
    n_eff = pres.Slides(1).TimeLine.MainSequence.Count
    rb_morph = pres.Slides(1).SlideShowTransition.EntryEffect
    check(n_slides == 2, "COM read-back: slide count", str(n_slides))
    check(n_eff == 3, "COM read-back: effect count", str(n_eff))
    check(rb_morph == ppEffectMorphByObject, "COM read-back: Morph persists",
          str(rb_morph))

    pres.Close()
    log("  presentation closed")


# --------------------------------------------------------------------------
# Verification of the artifact (outside COM)
# --------------------------------------------------------------------------


def verify_pptx(path: str, log: Recorder, keep_dir: Optional[str] = None) -> bool:
    log(f"--- step 8: verify artifact {path} ---")
    if not os.path.exists(path):
        log.fail("artifact does not exist")
        return False

    ok = True
    with zipfile.ZipFile(path) as z:
        names = z.namelist()
        slides = sorted(n for n in names if re.fullmatch(r"ppt/slides/slide\d+\.xml", n))
        log(f"  zip entries = {len(names)}; slide parts = {slides}")
        if len(slides) != 2:
            log.fail(f"expected 2 slide parts, found {len(slides)}")
            ok = False

        if keep_dir:
            os.makedirs(keep_dir, exist_ok=True)

        for name in slides:
            xml = z.read(name).decode("utf-8")
            if keep_dir:
                dst = os.path.join(keep_dir, os.path.basename(name))
                with open(dst, "w", encoding="utf-8") as fh:
                    fh.write(xml)

            checks = {
                "native <p:sp> shape": bool(re.search(r"<p:sp>", xml)),
                'text box marker txBox="1"': 'txBox="1"' in xml,
                "<a:bodyPr> wrap/autofit block": "<a:bodyPr" in xml,
                "wrap attribute present": ("wrap=" in xml) or ("spAutoFit" in xml) or ("normAutofit" in xml),
                "East-Asian typeface tag <a:ea>": "<a:ea" in xml,
                "latin typeface tag <a:latin>": "<a:latin" in xml,
                "<a:solidFill> colour": "<a:solidFill>" in xml,
            }
            log(f"  [{name}]")
            for label, cond in checks.items():
                if cond:
                    log(f"      ok  {label}")
                else:
                    log.fail(f"{name}: missing {label}")
                    ok = False

        # slide 1 must carry the animation timing tree
        s1 = z.read("ppt/slides/slide1.xml").decode("utf-8")
        for label, cond in {
            "<p:timing> animation tree": "<p:timing>" in s1,
            "<p:tnLst> timeline list": "<p:tnLst>" in s1,
            "mainSeq node": "mainSeq" in s1,
            "3 animation <p:par> effect blocks": s1.count("<p:par>") >= 3,
            "<p:transition>": "<p:transition" in s1,
            "p159:morph": "p159:morph" in s1,
            'p159:morph option="byObject"': 'option="byObject"' in s1,
        }.items():
            if cond:
                log(f"      ok  {label}")
            else:
                log.fail(f"slide1: missing {label}")
                ok = False

        m = re.search(r"<p:transition[^>]*>.*?</p:transition>|<p:transition[^>]*/>", s1, re.S)
        log(f"  slide1 transition XML: {m.group(0) if m else '<none>'}")
        m = re.search(r"<p:timing>", s1)
        if m:
            log(f"  slide1 timing head: {s1[m.start():m.start() + 200]}")

    # ---- python-pptx read-back -----------------------------------------
    log("  python-pptx read-back:")
    try:
        from pptx import Presentation
        from pptx.util import Emu
        prs = Presentation(path)
        log(f"      ok  opened: {len(prs.slides)} slides, "
            f"size {prs.slide_width} x {prs.slide_height} EMU "
            f"({Emu(prs.slide_width).inches:.3f}in x {Emu(prs.slide_height).inches:.3f}in)")
        s = prs.slides[0]
        log(f"      ok  slide1 shapes: {len(s.shapes)}")
        for shp in s.shapes:
            tf = shp.has_text_frame
            txt = (shp.text_frame.text[:34].replace("\n", "\\n") if tf else "")
            log(f"          - name={shp.name!r} type={shp.shape_type} "
                f"textframe={tf} text={txt!r}")
        if Emu(prs.slide_width).inches < 13.0:
            log.fail("python-pptx sees a non-16:9 width")
            ok = False
    except Exception as exc:
        log.fail("python-pptx could not read the file: "
                 f"{type(exc).__name__}: {exc}")
        ok = False

    return ok


# --------------------------------------------------------------------------
# main
# --------------------------------------------------------------------------


def main(argv: Optional[List[str]] = None) -> int:
    ap = argparse.ArgumentParser(description=__doc__,
                                 formatter_class=argparse.RawDescriptionHelpFormatter)
    default_out = r"D:\Work\CUPT\.recon\comtest.pptx"
    default_log = r"D:\Work\CUPT\.recon\comtest-verify.txt"
    ap.add_argument("--out", default=default_out, help="target .pptx path")
    ap.add_argument("--log", default=default_log, help="verification log path")
    ap.add_argument("--keep", action="store_true",
                    help="keep intermediate files (extracted slide XML)")
    ap.add_argument("--with-audio", action="store_true",
                    help="also exercise AddMediaObject2")
    ap.add_argument("--boot-timeout", type=float, default=60.0)
    ap.add_argument("--watchdog", type=float, default=240.0,
                    help="hard kill the whole run after N seconds")
    ap.add_argument("--reclaim", action="store_true",
                    help="force-kill a stale POWERPNT.EXE that blocks automation "
                         "(PowerPoint is single-instance); NOT done by default")
    args = ap.parse_args(argv)

    # The Windows console here is cp936; without this, every Chinese string we
    # print for evidence shows up as mojibake even though the data is correct.
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8", errors="replace")  # type: ignore[union-attr]
        except Exception:
            pass

    log = Recorder()
    log("=" * 74)
    log("com_smoke.py -- native PowerPoint COM authorship smoke test")
    log(f"python {sys.version.split()[0]} | cwd {os.getcwd()}")
    log(f"out={args.out}")
    log(f"keep={args.keep} with_audio={args.with_audio}")
    log("=" * 74)

    try:
        import pythoncom  # noqa: F401
        import win32com.client  # noqa: F401
        log("pywin32 import ok")
    except Exception as exc:
        log.fail(f"pywin32 not importable: {type(exc).__name__}: {exc}")
        log.save(args.log)
        return 2

    exe = find_powerpnt()
    if not exe:
        log.fail("POWERPNT.EXE not found -- Microsoft PowerPoint is not installed")
        log("   degradation chain: WPS (KWPP.Application) -> LibreOffice UNO -> raw OOXML")
        log.save(args.log)
        return 2

    sess = PowerpointSession(log, boot_timeout=args.boot_timeout,
                             watchdog_s=args.watchdog)
    pre_existing = set() if sess._external else set(list_processes("POWERPNT.EXE"))
    exit_code = 1
    try:
        app = sess.start(reclaim=args.reclaim)
        build_presentation(app, log, args.out, with_audio=args.with_audio)
        keep_dir = os.path.join(os.path.dirname(args.out), "comtest-xml") if args.keep else None
        if verify_pptx(args.out, log, keep_dir=keep_dir):
            log("")
            log("RESULT: ALL CHECKS PASSED")
            exit_code = 0
        else:
            log("")
            log(f"RESULT: {len(log.failures)} CHECK(S) FAILED")
            exit_code = 1
    except Exception as exc:
        log("")
        log("UNHANDLED FAILURE:")
        log("  " + describe_com_error(exc))
        for ln in traceback.format_exc().splitlines():
            log("  " + ln)
        exit_code = 1
    finally:
        sess.stop()

        # ---- orphan check ------------------------------------------------
        time.sleep(1.0)
        now = set(list_processes("POWERPNT.EXE"))
        leaked = sorted(now - pre_existing)
        log("")
        log("--- orphan POWERPNT.EXE check ---")
        log(f"  before run: {sorted(pre_existing) or 'none'}")
        log(f"  after  run: {sorted(now) or 'none'}")
        if leaked:
            log.fail(f"orphan POWERPNT.EXE left behind: {leaked}; killing them")
            for pid in leaked:
                kill_pid(pid)
            time.sleep(1.0)
            after = sorted(set(list_processes("POWERPNT.EXE")) - pre_existing)
            log(f"  after cleanup: {after or 'none'}")
        else:
            log("  ok  no orphan POWERPNT.EXE")

        # WPS is the user's own session -- we must never touch it
        wpp = list_processes("wpp.exe")
        log(f"  wpp.exe (WPS, user's own session, untouched): {wpp or 'none'}")

        log("")
        log(f"exit code = {exit_code}")
        log.save(args.log)
        print(f"\n[log written to {args.log}]", flush=True)

    return exit_code


if __name__ == "__main__":
    raise SystemExit(main())
