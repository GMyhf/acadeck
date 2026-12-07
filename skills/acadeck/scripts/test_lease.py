#!/usr/bin/env python
"""Single-writer lease tests -- offline, no PowerPoint needed.

Concurrency really did bite: a build ran while another agent held PowerPoint and
the first COM call came back ``RPC_E_DISCONNECTED``. The lease is what prevents
that, so it gets its own test rather than being trusted.

Checks
------
1. a second acquirer blocks (returns False) while the first holds the lease;
2. after release the second one succeeds;
3. an abandoned lock (stale heartbeat) is reclaimed instead of deadlocking;
4. status() reports the current holder.

Uses a private lock name so it never collides with a real build in progress.

Exit codes: 0 all passed, 1 failure.
"""
from __future__ import annotations

import multiprocessing as mp
import os
import sys
import time
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

import ppt_lockd

LOCK = "acadeck.lease-selftest"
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


def _holder(ready, done) -> None:
    ok = ppt_lockd.acquire(name=LOCK, owner="holder", timeout=3.0)
    ready.set()
    if ok:
        time.sleep(2.5)
        ppt_lockd.release(name=LOCK)


def main() -> int:
    for stream in (sys.stdout, sys.stderr):
        enc = (getattr(stream, "encoding", "") or "").lower().replace("-", "")
        if enc != "utf8":
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")  # type: ignore[union-attr]
            except (AttributeError, ValueError):
                pass

    ppt_lockd.release(name=LOCK)                     # start clean

    ctx = mp.get_context("spawn")
    ready, done = ctx.Event(), ctx.Event()
    holder = ctx.Process(target=_holder, args=(ready, done), daemon=True)
    holder.start()
    check("holder took the lease", ready.wait(6.0))

    got = ppt_lockd.acquire(name=LOCK, owner="second", timeout=1.0)
    check("second acquirer is refused while held", got is False)

    info = ppt_lockd.read_lock(name=LOCK)
    check("lock file records the holder",
          bool(info) and str(info.get("owner")) == "holder", str(info)[:120])

    holder.join(timeout=8.0)
    done.set()

    got2 = ppt_lockd.acquire(name=LOCK, owner="second", timeout=2.0)
    check("after release the next acquirer wins", got2 is True)
    ppt_lockd.release(name=LOCK)

    # stale lock: pretend a dead process left it behind
    path = ppt_lockd.lock_path(LOCK)
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(
        '{"pid": 999999, "host": "%s", "owner": "ghost", "deck": "",'
        ' "acquired_at": 0, "heartbeat": 0, "note": "stale"}'
        % os.uname().nodename if hasattr(os, "uname") else
        '{"pid": 999999, "host": "x", "owner": "ghost", "deck": "",'
        ' "acquired_at": 0, "heartbeat": 0, "note": "stale"}',
        encoding="utf-8",
    )
    got3 = ppt_lockd.acquire(name=LOCK, owner="reclaimer", timeout=2.0)
    check("an abandoned lock is reclaimed", got3 is True)
    ppt_lockd.release(name=LOCK)
    check("lock file removed after release", not path.exists())

    print(f"\n{passed} passed, {len(failed)} failed")
    for f in failed:
        print(f"  - {f}")
    return 0 if not failed else 1


if __name__ == "__main__":
    raise SystemExit(main())
