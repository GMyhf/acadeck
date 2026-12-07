#!/usr/bin/env python
"""Cross-process lease broker for the single PowerPoint automation server.

Why a daemon-ish lock instead of "be careful"
---------------------------------------------
PowerPoint runs as one process that hosts many windows, and every automation
client talks to *that* server. Two agent sessions that both drive it will fight
over ``Presentations`` / ``ActivePresentation`` and can corrupt each other's
work. Multiple conversations cannot negotiate through chat, so the exclusion has
to live outside the conversation: a lock file in a stable per-user location.

What it does *not* do
---------------------
It never touches a PowerPoint that a human opened by hand. It only serialises
our own automation clients. A human double-clicking a deck is unaffected.

Layout of the lock
------------------
``%LOCALAPPDATA%\\acadeck\\locks\\<name>.json``::

    {"pid": 1234, "host": "PC", "owner": "session-abc", "deck": "...",
     "acquired_at": 1764..., "heartbeat": 1764..., "note": "..."}

Staleness: a lease whose PID is no longer alive is reclaimed automatically.
A lease also expires when its heartbeat is older than ``--stale-sec``.

Usage
-----
    python ppt_lockd.py status
    python ppt_lockd.py acquire --owner wang --timeout 300
    python ppt_lockd.py release
    python ppt_lockd.py watch            # 每秒打印一次持有者

As a library::

    from ppt_lockd import ppt_lease
    with ppt_lease(owner="session-abc", timeout=120):
        ...drive PowerPoint...

Exit codes: 0 ok, 1 busy/not held, 2 usage.
"""
from __future__ import annotations

import argparse
import json
import os
import socket
import sys
import time
from contextlib import contextmanager
from pathlib import Path

LOCK_NAME = "powerpoint"
DEFAULT_STALE_SEC = 1800        # 30 min without heartbeat = dead


def _force_utf8_stdout() -> None:
    for stream in (sys.stdout, sys.stderr):
        enc = (getattr(stream, "encoding", "") or "").lower().replace("-", "")
        if enc != "utf8":
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")  # type: ignore[union-attr]
            except (AttributeError, ValueError):
                pass


SUITES = {"powerpoint": "POWERPNT.EXE", "wps": "wpp.exe"}


def find_suite_pids() -> dict[str, list[int]]:
    """Which office suites are running right now, and with which PIDs.

    This matters because WPS registers the ``PowerPoint.Application`` ProgID too:
    with WPS open, ``GetActiveObject`` can hand back WPS instead of PowerPoint,
    and WPS silently drops every animation on save. acadeck drives **Microsoft
    PowerPoint only**; the other suite must either be closed or be bypassed by
    binding through the frame window (which the driver does automatically).
    """
    import re
    import subprocess
    out: dict[str, list[int]] = {}
    for key, exe in SUITES.items():
        try:
            raw = subprocess.run(["tasklist", "/FI", f"IMAGENAME eq {exe}", "/FO", "CSV", "/NH"],
                                 capture_output=True, timeout=15).stdout
        except Exception:                    # noqa: BLE001
            out[key] = []
            continue
        text = raw.decode("utf-8", "ignore")
        pids = [int(m) for m in re.findall(r'"' + re.escape(exe) + r'","(\d+)"', text, re.I)]
        out[key] = pids
    return out


def isolation_report() -> tuple[str, str]:
    """Return ``(state, advice)`` for the "which suite am I driving" question."""
    found = find_suite_pids()
    ppt, wps = found.get("powerpoint", []), found.get("wps", [])
    if not ppt and not wps:
        return "clean", "没有 Office 进程在跑；将启动 Microsoft PowerPoint。"
    if wps and not ppt:
        return ("wps-only",
                "检测到 WPS 正在运行（wpp.exe）。本技能只用 Microsoft PowerPoint："
                "WPS 会把动画静默丢掉。请关闭 WPS，或设置 ACADECK_ALLOW_WPS=1 仅做无动画草稿。")
    if wps and ppt:
        return ("both",
                "PowerPoint 与 WPS 同时在跑。驱动会按窗口绑定到 PowerPoint、隔离 WPS；"
                "若仍报绑到 WPS，请关闭 WPS 后重试。")
    return "ppt-only", "只有 Microsoft PowerPoint 在跑，状态正常。"


def lock_dir() -> Path:
    """A stable, per-user location that every session resolves identically."""
    base = os.environ.get("ACADECK_LOCK_DIR")
    if base:
        p = Path(base)
    else:
        root = os.environ.get("LOCALAPPDATA") or os.environ.get("TEMP") or str(Path.home())
        p = Path(root) / "acadeck" / "locks"
    p.mkdir(parents=True, exist_ok=True)
    return p


def lock_path(name: str = LOCK_NAME) -> Path:
    return lock_dir() / f"{name}.json"


def pid_alive(pid: int) -> bool:
    """Windows-safe liveness probe (os.kill(pid, 0) is not reliable here)."""
    if pid <= 0:
        return False
    if os.name == "nt":
        import ctypes
        PROCESS_QUERY_LIMITED_INFORMATION = 0x1000
        k32 = ctypes.windll.kernel32
        handle = k32.OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, False, pid)
        if not handle:
            return False
        try:
            code = ctypes.c_ulong()
            ok = k32.GetExitCodeProcess(handle, ctypes.byref(code))
            return bool(ok) and code.value == 259      # STILL_ACTIVE
        finally:
            k32.CloseHandle(handle)
    try:
        os.kill(pid, 0)
        return True
    except OSError:
        return False


def read_lock(name: str = LOCK_NAME) -> dict | None:
    path = lock_path(name)
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except (FileNotFoundError, json.JSONDecodeError, OSError):
        return None


def is_stale(info: dict | None, stale_sec: float = DEFAULT_STALE_SEC) -> bool:
    if not info:
        return True
    if not pid_alive(int(info.get("pid", 0))):
        return True
    hb = float(info.get("heartbeat") or info.get("acquired_at") or 0)
    return (time.time() - hb) > stale_sec


def _try_create(path: Path, payload: dict) -> bool:
    """Atomically create the lock file; False if someone else won the race."""
    try:
        fd = os.open(str(path), os.O_CREAT | os.O_EXCL | os.O_WRONLY)
    except FileExistsError:
        return False
    with os.fdopen(fd, "w", encoding="utf-8") as fh:
        json.dump(payload, fh, ensure_ascii=False, indent=2)
    return True


def acquire(name: str = LOCK_NAME, owner: str = "", deck: str = "",
            timeout: float = 300.0, stale_sec: float = DEFAULT_STALE_SEC,
            poll: float = 1.0, verbose: bool = False) -> bool:
    path = lock_path(name)
    me = {
        "pid": os.getpid(),
        "host": socket.gethostname(),
        "owner": owner or f"pid-{os.getpid()}",
        "deck": deck,
        "acquired_at": time.time(),
        "heartbeat": time.time(),
        "note": "",
    }
    # Re-entrant within one process: the lease guards against OTHER sessions,
    # not against a second driver in the same script. Without this, code like
    # "open_skeleton() then use another driver" deadlocks on its own lock.
    current = read_lock(name)
    if current and int(current.get("pid", -1)) == os.getpid():
        current["depth"] = int(current.get("depth", 1)) + 1
        try:
            path.write_text(json.dumps(current, ensure_ascii=False, indent=2),
                            encoding="utf-8")
        except OSError:
            pass
        if verbose:
            print(f"lease re-entered (depth={current['depth']})")
        return True

    deadline = time.time() + max(timeout, 0)
    announced = False
    while True:
        if _try_create(path, me):
            if verbose:
                print(f"lease acquired: {path}")
            return True

        info = read_lock(name)
        if is_stale(info, stale_sec):
            # reclaim: remove then race for creation again
            try:
                path.unlink()
                if verbose:
                    print(f"reclaimed stale lease (pid={info.get('pid') if info else '?'})")
            except FileNotFoundError:
                pass
            except OSError:
                pass
            continue

        if not announced:
            who = (info or {}).get("owner", "?")
            held = time.time() - float((info or {}).get("acquired_at", time.time()))
            print(f"waiting: PowerPoint is leased by {who!r} for {held:.0f}s "
                  f"(timeout {timeout:.0f}s)", file=sys.stderr)
            announced = True

        if time.time() >= deadline:
            return False
        time.sleep(poll)


def heartbeat(name: str = LOCK_NAME) -> bool:
    """Refresh the lease we hold; returns False if we no longer hold it."""
    path = lock_path(name)
    info = read_lock(name)
    if not info or int(info.get("pid", -1)) != os.getpid():
        return False
    info["heartbeat"] = time.time()
    tmp = path.with_suffix(".tmp")
    tmp.write_text(json.dumps(info, ensure_ascii=False, indent=2), encoding="utf-8")
    os.replace(tmp, path)
    return True


def release(name: str = LOCK_NAME, force: bool = False) -> bool:
    path = lock_path(name)
    info = read_lock(name)
    if info is None:
        return True
    if not force and int(info.get("pid", -1)) != os.getpid():
        print(f"refusing to release a lease held by pid={info.get('pid')} "
              f"owner={info.get('owner')!r} (use --force)", file=sys.stderr)
        return False
    depth = int(info.get("depth", 1))
    if depth > 1 and not force:
        info["depth"] = depth - 1
        try:
            path.write_text(json.dumps(info, ensure_ascii=False, indent=2),
                            encoding="utf-8")
        except OSError:
            pass
        return True
    try:
        path.unlink()
    except FileNotFoundError:
        pass
    return True


@contextmanager
def ppt_lease(owner: str = "", deck: str = "", timeout: float = 300.0,
              name: str = LOCK_NAME, stale_sec: float = DEFAULT_STALE_SEC):
    """Context manager used by the driver: acquire on enter, release on exit."""
    if not acquire(name=name, owner=owner, deck=deck, timeout=timeout,
                   stale_sec=stale_sec):
        raise TimeoutError(
            f"PowerPoint lease not obtained within {timeout:.0f}s; "
            f"another session is driving the automation server")
    try:
        yield
    finally:
        release(name=name)


def describe(name: str = LOCK_NAME) -> str:
    info = read_lock(name)
    if info is None:
        return "free"
    state = "stale" if is_stale(info) else "held"
    age = time.time() - float(info.get("acquired_at") or time.time())
    return (f"{state}: owner={info.get('owner')!r} pid={info.get('pid')} "
            f"host={info.get('host')} deck={info.get('deck') or '-'} "
            f"age={age:.0f}s  ({lock_path(name)})")


def main(argv: list[str] | None = None) -> int:
    _force_utf8_stdout()
    ap = argparse.ArgumentParser(description="Lease broker for the PowerPoint server.")
    ap.add_argument("action",
                    choices=["acquire", "release", "status", "watch", "heartbeat",
                             "hold", "suites"])
    ap.add_argument("--name", default=LOCK_NAME)
    ap.add_argument("--owner", default=os.environ.get("DSH_SESSION_ID", ""))
    ap.add_argument("--deck", default="")
    ap.add_argument("--timeout", type=float, default=300.0)
    ap.add_argument("--stale-sec", type=float, default=DEFAULT_STALE_SEC)
    ap.add_argument("--force", action="store_true")
    args = ap.parse_args(argv)

    if args.action == "status":
        print(describe(args.name))
        state, advice = isolation_report()
        print(f"suites: {state}")
        print(f"advice: {advice}")
        return 0
    if args.action == "suites":
        state, advice = isolation_report()
        found = find_suite_pids()
        print(f"powerpoint: {found.get('powerpoint') or '-'}")
        print(f"wps       : {found.get('wps') or '-'}")
        print(f"state     : {state}")
        print(f"advice    : {advice}")
        return 0 if state in ("clean", "ppt-only", "both") else 1
    if args.action == "watch":
        try:
            while True:
                print(time.strftime("%H:%M:%S"), describe(args.name), flush=True)
                time.sleep(1)
        except KeyboardInterrupt:
            return 0
    if args.action == "acquire":
        ok = acquire(args.name, args.owner, args.deck, args.timeout,
                     args.stale_sec, verbose=True)
        print(describe(args.name))
        return 0 if ok else 1
    if args.action == "release":
        ok = release(args.name, force=args.force)
        print(describe(args.name))
        return 0 if ok else 1
    if args.action == "hold":
        # Foreground daemon: keeps the lease alive while this process runs.
        # Run it as a background job; Ctrl-C (or killing it) releases cleanly.
        ok = acquire(args.name, args.owner, args.deck, args.timeout,
                     args.stale_sec, verbose=True)
        if not ok:
            print(describe(args.name))
            return 1
        print(describe(args.name), flush=True)
        try:
            while True:
                time.sleep(5)
                if not heartbeat(args.name):
                    print("lease lost (another process reclaimed it)", file=sys.stderr)
                    return 1
        except KeyboardInterrupt:
            release(args.name, force=True)
            return 0
    if args.action == "heartbeat":
        ok = heartbeat(args.name)
        print("refreshed" if ok else "not held by this process")
        return 0 if ok else 1
    return 2


if __name__ == "__main__":
    raise SystemExit(main())
