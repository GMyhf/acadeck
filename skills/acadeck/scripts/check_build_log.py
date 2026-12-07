#!/usr/bin/env python
"""Did anyone actually look at each page? Read the build log and say so.

The skill's rule is not "no scripts" -- batch helpers are fine. The rule is that
**every page gets made, rendered and looked at before the next one starts**.
That is a process property, so it has to be measured from the process record:
`page_session.py` writes one JSON line per action to `<deck dir>/build.log`.

    python check_build_log.py --deck work/x/deck.pptx
    python check_build_log.py --deck work/x/deck.pptx --json work/x/log.json

Reported per page: actions, whether a render happened after the page was created
and before the next page, and whether `done` ran (strip placeholders + fit text).

Verdicts: ``looked`` (made → rendered → finished), ``unseen`` (no render),
``unfinished`` (no done). Exit 1 when any page is unseen or unfinished.
"""
from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path


def _force_utf8() -> None:
    for stream in (sys.stdout, sys.stderr):
        enc = (getattr(stream, "encoding", "") or "").lower().replace("-", "")
        if enc != "utf8":
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")  # type: ignore[union-attr]
            except (AttributeError, ValueError):
                pass


def read_log(path: Path) -> list[dict]:
    if not path.is_file():
        return []
    events = []
    for line in path.read_text(encoding="utf-8").splitlines():
        line = line.strip()
        if not line:
            continue
        try:
            events.append(json.loads(line))
        except json.JSONDecodeError:
            continue
    return events


def analyse(events: list[dict]) -> list[dict]:
    """Fold the log into one row per page."""
    pages: dict[int, dict] = {}
    order: list[int] = []
    current = None
    for ev in events:
        action = ev.get("action", "")
        page = int(ev.get("page") or 0)
        if action == "page":
            current = page
            pages[page] = {"page": page, "actions": 0, "rendered": False,
                           "finished": False, "reviewed": False,
                           "agents": set(), "title": ev.get("detail", "")}
            order.append(page)
            continue
        target = page or current
        if not target or target not in pages:
            continue
        row = pages[target]
        row["actions"] += 1
        if ev.get("agent"):
            row["agents"].add(str(ev["agent"]))
        if action == "render":
            row["rendered"] = True
        elif action == "done":
            row["finished"] = True
        elif action == "review":
            row["finished"] = True
            row["reviewed"] = True
    for row in pages.values():
        row["agents"] = sorted(row["agents"])
        if len(row["agents"]) > 1:
            row["verdict"] = "multi-agent"        # 一页被两个代理改过：责任不清
        elif not row["rendered"]:
            row["verdict"] = "unseen"
        elif not row["finished"]:
            row["verdict"] = "unfinished"
        elif not row["reviewed"]:
            row["verdict"] = "no-review"          # 建完收尾了，但没人对内容下判断
        else:
            row["verdict"] = "looked"
    return [pages[i] for i in order]


def main(argv: list[str] | None = None) -> int:
    _force_utf8()
    ap = argparse.ArgumentParser(description="Was each page rendered and finished?")
    ap.add_argument("--deck", required=True)
    ap.add_argument("--json")
    ap.add_argument("--main-agent", default="",
                    help="主 agent 的名字；若某页由它亲手完成则报 main-agent")
    args = ap.parse_args(argv)

    deck = Path(args.deck)
    log = deck.parent / "build.log"
    rows = analyse(read_log(log))

    print(f"过程体检 · {deck.name}（{log.name}）")
    print("-" * 56)
    if not rows:
        print("  没有 build.log：这一份不是用 page_session 逐页建的，")
        print("  无法判断每页有没有被看过。请用 page_session.py 重做，")
        print("  或手工补一份日志说明每页的渲染时间。")
        return 1

    if args.main_agent:
        for r in rows:
            if r["agents"] == [args.main_agent]:
                r["verdict"] = "main-agent"       # 页代理缺席，主 agent 自己上了
    bad = [r for r in rows if r["verdict"] != "looked"]
    marks = {"looked": "ok  ", "unseen": "未看", "unfinished": "未收尾",
             "no-review": "未评审", "multi-agent": "多代理", "main-agent": "主代理"}
    for r in rows:
        who = ",".join(r["agents"])[:18] or "-"
        print(f"  [{marks[r['verdict']]}] p{r['page']:<3} 动作 {r['actions']:>2} "
              f"代理 {who:18s} {r['title'][:24]}")

    if args.json:
        Path(args.json).write_text(json.dumps(rows, ensure_ascii=False, indent=2),
                                   encoding="utf-8")
    print(f"\n{len(rows) - len(bad)}/{len(rows)} 页做到「建→看→收尾」")
    return 1 if bad else 0


if __name__ == "__main__":
    raise SystemExit(main())
