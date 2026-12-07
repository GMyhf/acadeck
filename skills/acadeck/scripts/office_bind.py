#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""Bind a **genuine** Microsoft Office COM server -- or refuse to work.

Why this exists
---------------
On this machine WPS Office hijacks the Office ProgIDs: the registry
``LocalServer32`` of Word's CLSID and PowerPoint's CLSID point at
``wpp.exe`` / ``wps.exe``.  A ``Dispatch("Word.Application")`` therefore starts
**WPS**, and WPS lies about its identity:

* ``Name``    -> ``"Microsoft Word"``      (looks right)
* ``Version`` -> ``"14.0"``                (looks right -- it is WPS's fake)
* ``Path``    -> ``D:\\Program Files\\Kingsoft\\WPS Office\\...``  <- the only honest one

Everything else fails quietly afterwards: WPS's ``OMaths.BuildUp`` is a stub,
WPS drops every animation on save and then fails ``SaveAs``.  So the rule is:

    **Bind, then read ``Path``.  Genuine == ``"microsoft office"`` in ``Path``.**

``Path`` is a *directory* (``...\\Root\\Office16``), not the executable, and it
is the same shape for Word and PowerPoint.

Measured facts (2026-12-06, Office 2021 ProPlus x64 16.0.14326)
--------------------------------------------------------------
* ``pythoncom.GetActiveObject("Word.Application")`` fails with
  ``0x800401E3`` ("操作无法使用") when no Word is running -- it does **not**
  start WPS, which is exactly why the ROT is the safe way in.  ``Dispatch`` is
  what summons WPS, so this module never calls it.
* Launching ``...\\Microsoft Office\\Root\\Office16\\WINWORD.EXE`` and polling the
  ROT binds within a few seconds: ``Name="Microsoft Word"``,
  ``Path="...\\Root\\Office16"``, ``Version="16.0"``.
* The ROT registers an Office automation server under the *CLSID* moniker
  (``!{91493441-5A91-11CF-8700-00AA0060263B}`` for PowerPoint), not under the
  ProgID, so ``GetActiveObject`` is the supported lookup; the CLSID enumeration
  below is only a last resort for the "WPS and Office both registered" case.
* PowerPoint is a per-user singleton: when it already runs, launching
  ``POWERPNT.EXE /Automation`` joins that instance instead of starting a second
  one, so ``bind_powerpoint`` may legally return an instance it did not create.
  That is why quitting is always the *caller's* decision (see ``bind``'s
  ``on_info["launched"]``).

Usage
-----
As a library::

    from office_bind import bind_word, bind_powerpoint, describe

    word = bind_word()                 # raises BindError if only WPS answers
    print(describe(word))
    ppt = bind_powerpoint()            # same contract, PowerPoint side

Command line::

    python office_bind.py --self-test  # Name/Path/Version of both servers
    python office_bind.py --self-test --keep   # leave launched apps running

Exit codes for ``--self-test``: 0 both genuine, 1 bound to WPS, 2 nothing bound.
"""
from __future__ import annotations

import argparse
import os
import sys
import time
from typing import Any, Dict, Iterable, List, Optional, Sequence

__all__ = [
    "BindError",
    "MICROSOFT_MARK",
    "WORD_PROGID",
    "POWERPOINT_PROGID",
    "WORD_CANDIDATES",
    "POWERPOINT_CANDIDATES",
    "describe",
    "is_genuine",
    "is_genuine_path",
    "bind",
    "bind_word",
    "bind_powerpoint",
    "quit_app",
]

#: Marker every genuine Office install has in ``Application.Path``.
MICROSOFT_MARK = "microsoft office"

WORD_PROGID = "Word.Application"
POWERPOINT_PROGID = "PowerPoint.Application"

#: CLSIDs used by the ROT as ``!{CLSID}``; only needed for the last-resort lookup.
WORD_CLSID = "{000209FF-0000-0000-C000-000000000046}"
POWERPOINT_CLSID = "{91493441-5A91-11CF-8700-00AA0060263B}"

WORD_CANDIDATES: tuple = (
    r"C:\Program Files\Microsoft Office\Root\Office16\WINWORD.EXE",
    r"C:\Program Files (x86)\Microsoft Office\Root\Office16\WINWORD.EXE",
    r"C:\Program Files\Microsoft Office\Office16\WINWORD.EXE",
)
POWERPOINT_CANDIDATES: tuple = (
    r"C:\Program Files\Microsoft Office\Root\Office16\POWERPNT.EXE",
    r"C:\Program Files (x86)\Microsoft Office\Root\Office16\POWERPNT.EXE",
    r"C:\Program Files\Microsoft Office\Office16\POWERPNT.EXE",
)


class BindError(RuntimeError):
    """No genuine Office server could be bound.

    ``detail`` carries the machine-readable reason so callers can branch without
    parsing the message: ``"wps"`` (a WPS server answered), ``"missing"`` (no
    genuine executable), ``"timeout"`` (launched but never registered) or
    ``"other"``.
    """

    def __init__(self, message: str, *, detail: str = "other",
                 path: str = "", exe: str = "") -> None:
        super().__init__(message)
        self.detail = detail
        self.path = path
        self.exe = exe


# --------------------------------------------------------------------------- #
# identity
# --------------------------------------------------------------------------- #
def _attr(app: Any, name: str) -> Any:
    try:
        return getattr(app, name, "")
    except Exception:                            # noqa: BLE001 - COM can throw anything
        return ""


def is_genuine_path(path: str) -> bool:
    """True when an ``Application.Path`` belongs to Microsoft Office.

    Only ``Path`` is trustworthy: on this machine WPS reports
    ``Name="Microsoft Word"`` and ``Version="14.0"`` while ``Path`` says
    ``Kingsoft``.  A missing/empty path is treated as *not* genuine -- the
    conservative side, because a wrong "yes" silently drives WPS.
    """
    return MICROSOFT_MARK in str(path or "").lower()


def is_genuine(app: Any) -> bool:
    """True when a bound ``Application`` is real Microsoft Office."""
    return is_genuine_path(str(_attr(app, "Path") or ""))


def describe(app: Any) -> Dict[str, Any]:
    """Return ``{name, path, version, genuine}`` for a bound application.

    Never raises: a COM server that cannot answer a property yields ``""``.
    ``genuine`` is derived from ``Path`` only (see :func:`is_genuine`).
    """
    path = str(_attr(app, "Path") or "")
    return {
        "name": str(_attr(app, "Name") or ""),
        "path": path,
        "version": str(_attr(app, "Version") or ""),
        "genuine": is_genuine_path(path),
    }


# --------------------------------------------------------------------------- #
# binding
# --------------------------------------------------------------------------- #
def _rot_active(progid: str) -> Optional[Any]:
    """Late-bound bind to the running automation server, or ``None``.

    Late binding (``win32com.client.dynamic``) is deliberate: WPS registers its
    own type library under Office's shared GUID, so ``gencache.EnsureDispatch``
    builds a module from WPS metadata and then fails with ``RPC_S_UNKNOWN_IF``
    against the real server (measured in ``ppt_driver``).
    """
    import pythoncom
    import win32com.client.dynamic as wcdyn

    try:
        unknown = pythoncom.GetActiveObject(progid)
        return wcdyn.Dispatch(unknown.QueryInterface(pythoncom.IID_IDispatch))
    except Exception:                            # noqa: BLE001
        return None


def _rot_objects_by_clsid(clsid: str) -> List[Any]:
    """Every ROT object registered under ``!{CLSID}`` (last-resort lookup).

    Office registers its automation server with the CLSID moniker, not the
    ProgID.  Enumerating lets us find a genuine server when a *different*
    server (WPS) happens to answer ``GetActiveObject`` first.

    pywin32's ``IEnumMoniker.Next`` returns a 1-tuple and an *empty* tuple at the
    end -- not ``None``; both shapes are handled.
    """
    import pythoncom
    import win32com.client.dynamic as wcdyn

    out: List[Any] = []
    try:
        rot = pythoncom.GetRunningObjectTable()
        ctx = pythoncom.CreateBindCtx(0)
        enum = rot.EnumRunning()
    except Exception:                            # noqa: BLE001
        return out
    wanted = clsid.strip().strip("{}").lower()
    while True:
        try:
            item = enum.Next()
        except Exception:                        # noqa: BLE001
            break
        if not item:
            break
        moniker = item[0]
        try:
            name = str(moniker.GetDisplayName(ctx, None) or "")
        except Exception:                        # noqa: BLE001
            continue
        if wanted not in name.lower().replace("{", "").replace("}", ""):
            continue
        try:
            unknown = rot.GetObject(moniker)
            out.append(wcdyn.Dispatch(unknown.QueryInterface(pythoncom.IID_IDispatch)))
        except Exception:                        # noqa: BLE001
            continue
    return out


def _find_exe(candidates: Sequence[str]) -> Optional[str]:
    return next((c for c in candidates if os.path.isfile(c)), None)


def _decode(raw: bytes) -> str:
    """Decode console output: Chinese Windows prints GBK, not UTF-8.

    ``subprocess.run(text=True)`` under ``-X utf8`` raises ``UnicodeDecodeError``
    on ``tasklist``/``taskkill`` output (measured in ``ppt_driver``), so every
    helper here decodes bytes itself.
    """
    for enc in ("utf-8", "gbk", "cp936", "latin-1"):
        try:
            return (raw or b"").decode(enc)
        except UnicodeDecodeError:
            continue
    return ""


def _pid_alive(pid: Optional[int]) -> bool:
    """Is this pid still running?  ``tasklist`` based: no win32 handle leaks."""
    if not pid:
        return False
    try:
        import subprocess
        proc = subprocess.run(["tasklist", "/FI", f"PID eq {int(pid)}",
                               "/FO", "CSV", "/NH"],
                              capture_output=True, timeout=20)
    except Exception:                            # noqa: BLE001
        return False
    return f'"{int(pid)}"' in _decode(proc.stdout or b"")


def _kill(pid: Optional[int]) -> bool:
    """Force-terminate a process this module started (best effort)."""
    if not pid:
        return False
    try:
        import subprocess
        return subprocess.run(["taskkill", "/PID", str(int(pid)), "/F"],
                              capture_output=True, timeout=30).returncode == 0
    except Exception:                            # noqa: BLE001
        return False


def _wait_exit(pid: Optional[int], seconds: float) -> bool:
    """Poll until the process is gone (``True``) or the deadline passes."""
    import time as _time

    if not pid:
        return True
    deadline = _time.time() + max(0.0, seconds)
    while _time.time() < deadline:
        if not _pid_alive(pid):
            return True
        _time.sleep(0.4)
    return not _pid_alive(pid)


def _launch(exe: str, args: str = "", *, hidden: bool = True) -> int:
    """Start an Office executable and return its pid.

    ``hidden`` runs it on an invisible window: fixtures must not pop onto the
    user's desktop (``ACADECK_HIDE_PPT`` has the same meaning elsewhere).
    """
    import win32process

    si = win32process.STARTUPINFO()
    si.dwFlags = 1                                # STARTF_USESHOWWINDOW
    si.wShowWindow = 0 if hidden else 1           # SW_HIDE / SW_SHOWNORMAL
    cmd = f'"{exe}" {args}'.strip()
    _h, _ht, pid, _tid = win32process.CreateProcess(
        exe, cmd, None, None, False, 0, None, os.path.dirname(exe), si)
    return int(pid)


def bind(
    progid: str,
    candidates: Sequence[str],
    *,
    require_ms: bool = True,
    launch: bool = True,
    timeout: float = 45.0,
    hidden: Optional[bool] = None,
    clsid: str = "",
    on_info: Optional[Dict[str, Any]] = None,
) -> Any:
    """Bind ``progid`` to a running server, launching ``candidates[0]`` if needed.

    Parameters
    ----------
    require_ms:
        ``True`` (default) means a server whose ``Path`` is not Microsoft Office
        raises :class:`BindError` instead of being returned.  Set it to
        ``False`` only for diagnostics.
    launch:
        When nothing is running, start the genuine executable and poll the ROT.
    timeout:
        Seconds to wait for the launched server to register.
    hidden:
        Hide the launched window.  Defaults to ``True`` unless the caller has
        ``ACADECK_HIDE_PPT`` explicitly off (``0``), matching the fixture rule.
    on_info:
        Filled with ``{"launched": bool, "pid": int|None, "progid": str,
        "path": str}`` -- callers must not quit an instance they did not launch
        (it may hold the user's work).

    Raises
    ------
    BindError
        ``detail="wps"`` when a non-Microsoft server answered and
        ``require_ms`` is on; ``"missing"`` when no genuine exe exists;
        ``"timeout"`` when the launched server never registered.
    """
    if hidden is None:
        hidden = os.environ.get("ACADECK_HIDE_PPT", "1").strip() not in ("0", "false", "False")

    info: Dict[str, Any] = {"launched": False, "pid": None, "progid": progid, "path": ""}
    if on_info is not None:
        on_info.update(info)

    def accept(app: Any) -> bool:
        path = str(_attr(app, "Path") or "")
        info["path"] = path
        if not require_ms:
            return True
        return is_genuine_path(path)

    last_path = ""
    # 1) an instance is already running?
    app = _rot_active(progid)
    if app is not None:
        if accept(app):
            if on_info is not None:
                on_info.update(info)
            return app
        # WPS (or an unknown server) answered. Do not return it; try harder.
        last_path = info["path"]

    if not launch:
        raise BindError(
            f"no genuine {progid} is running"
            + (f" (bound server Path={last_path!r})" if last_path else ""),
            detail="wps" if last_path else "missing", path=last_path)

    exe = _find_exe(candidates)
    if not exe:
        raise BindError(
            f"Microsoft Office executable not found for {progid}; looked in: "
            + ", ".join(candidates)
            + "  (WPS-only install: there is no COM path -- use the offline route)",
            detail="missing", path=last_path)

    args = "/Automation" if progid == POWERPOINT_PROGID else ""
    pid = _launch(exe, args, hidden=hidden)
    info["launched"] = True
    info["pid"] = pid
    if on_info is not None:
        on_info.update(info)

    deadline = time.time() + float(timeout)
    last = ""
    while time.time() < deadline:
        time.sleep(0.5)
        candidates_live: List[Any] = []
        app = _rot_active(progid)
        if app is not None:
            candidates_live.append(app)
        if not candidates_live and clsid:
            candidates_live.extend(_rot_objects_by_clsid(clsid))
        for cand in candidates_live:
            if accept(cand):
                if on_info is not None:
                    on_info.update(info)
                return cand
        last = info["path"] or "not registered in the ROT yet"

    _kill(pid)                                    # do not leave a half-started server
    raise BindError(
        f"{progid} did not come up as Microsoft Office within {timeout:g}s "
        f"(last bind: {last}). It is either still starting or WPS is holding the "
        f"automation slot; close WPS (wpp.exe / wps.exe) and retry.",
        detail="timeout", exe=exe, path=info["path"])


def bind_word(*, require_ms: bool = True, launch: bool = True,
              timeout: float = 45.0, hidden: Optional[bool] = None,
              on_info: Optional[Dict[str, Any]] = None) -> Any:
    """Return a genuine Microsoft Word ``Application`` (never WPS).

    The ProgID alone proves nothing (see the module docstring); ``Path`` is the
    only check.  Raises :class:`BindError` when only WPS can answer.
    """
    return bind(WORD_PROGID, WORD_CANDIDATES, require_ms=require_ms, launch=launch,
                timeout=timeout, hidden=hidden, clsid=WORD_CLSID, on_info=on_info)


def bind_powerpoint(*, require_ms: bool = True, launch: bool = True,
                    timeout: float = 60.0, hidden: Optional[bool] = None,
                    on_info: Optional[Dict[str, Any]] = None) -> Any:
    """Return a genuine Microsoft PowerPoint ``Application`` (never WPS).

    Note: ``PowerPointDriver`` in :mod:`ppt_driver` remains the recommended way
    to *drive* PowerPoint (lease, hidden desktop, window hygiene, WPS rebind by
    window).  This function is for callers that only need the server object and
    want the ``Path`` guarantee.
    """
    return bind(POWERPOINT_PROGID, POWERPOINT_CANDIDATES, require_ms=require_ms,
                launch=launch, timeout=timeout, hidden=hidden,
                clsid=POWERPOINT_CLSID, on_info=on_info)


def quit_app(app: Any, *, pid: Optional[int] = None, wait: float = 12.0) -> bool:
    """``Quit`` an application this run launched, then make sure it really exits.

    Measured 2026-12-06: Word accepted ``Quit()``, reported no error, and the
    process lived for ~6 more seconds (writing normal.dotm / draining the
    message queue).  Reporting "closed" at that point would be a lie, so this
    waits and -- only for a process *we* started -- terminates it if it is still
    alive after ``wait``.  Never call it on a borrowed instance.
    """
    ok = True
    try:
        app.Quit()
    except Exception:                            # noqa: BLE001
        ok = False
    if _wait_exit(pid, wait):
        return ok
    _kill(pid)
    return ok and _wait_exit(pid, 5.0)


# --------------------------------------------------------------------------- #
# CLI
# --------------------------------------------------------------------------- #
def _force_utf8() -> None:
    for stream in (sys.stdout, sys.stderr):
        enc = (getattr(stream, "encoding", "") or "").lower().replace("-", "")
        if enc != "utf8":
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")  # type: ignore[union-attr]
            except (AttributeError, ValueError):
                pass


def self_test(*, keep: bool = False, timeout: float = 60.0) -> int:
    """Print Name/Path/Version of Word and PowerPoint; non-zero if WPS answered."""
    _force_utf8()
    targets = (("Word", bind_word), ("PowerPoint", bind_powerpoint))
    wps = False
    bound = 0
    for label, fn in targets:
        info: Dict[str, Any] = {}
        print(f"{label}: binding ...", flush=True)
        try:
            app = fn(timeout=timeout, on_info=info)
        except BindError as exc:
            print(f"  UNAVAILABLE ({exc.detail}): {exc}", flush=True)
            if exc.detail == "wps":
                wps = True
            continue
        d = describe(app)
        bound += 1
        mark = "GENUINE" if d["genuine"] else "NOT Microsoft Office"
        print(f"  Name    : {d['name']}", flush=True)
        print(f"  Path    : {d['path']}", flush=True)
        print(f"  Version : {d['version']}", flush=True)
        print(f"  verdict : {mark}"
              f"  (launched={info.get('launched')}, pid={info.get('pid')})", flush=True)
        if not d["genuine"]:
            wps = True
        # Only a process this run started is closed; an instance the user (or
        # another agent) already had open is left alone.
        close = keep is False and bool(info.get("launched"))
        if close:
            ok = quit_app(app, pid=info.get("pid"))
            print(f"  cleanup : Quit() -> exited={ok}", flush=True)
        else:
            reason = "kept (--keep)" if keep else "not launched by this run"
            print(f"  cleanup : {reason}", flush=True)

    if wps:
        print("\nRESULT: a WPS server answered -- Path check failed (non-zero).",
              flush=True)
        return 1
    if bound < len(targets):
        print("\nRESULT: at least one Office server could not be bound "
              "(non-zero).", flush=True)
        return 2
    print("\nRESULT: both servers are genuine Microsoft Office.", flush=True)
    return 0


def main(argv: Optional[Sequence[str]] = None) -> int:
    ap = argparse.ArgumentParser(
        description="Bind genuine Microsoft Word / PowerPoint and prove it by Path.")
    ap.add_argument("--self-test", action="store_true",
                    help="print Name/Path/Version of both servers")
    ap.add_argument("--keep", action="store_true",
                    help="leave apps launched by the test running")
    ap.add_argument("--timeout", type=float, default=60.0)
    args = ap.parse_args(argv)
    if not args.self_test:
        ap.print_help()
        return 0
    return self_test(keep=args.keep, timeout=args.timeout)


if __name__ == "__main__":
    raise SystemExit(main())
