#!/usr/bin/env python
"""Page-level operations on an existing deck -- the *interactive* authoring path.

Why this exists
---------------
acadeck must not "batch build" a deck from a plan. The deck is the document; the
agent works on it page by page, the way a human does: add a blank page from a
layout, clone an existing one, move it, delete it, edit the objects on it.

Everything here mutates an **existing** ``.pptx`` and saves it back. Nothing
regenerates content: this module only touches structure (which pages exist and
in what order), never the design of a page.

Usage
-----
    python deck_ops.py deck.pptx list
    python deck_ops.py deck.pptx add-blank --layout "内容页" --count 3
    python deck_ops.py deck.pptx clone --index 4 --count 2
    python deck_ops.py deck.pptx move --from 7 --to 2
    python deck_ops.py deck.pptx delete --index 9 --count 2
    python deck_ops.py deck.pptx swap --a 3 --b 8
    python deck_ops.py deck.pptx layouts

As a library::

    from deck_ops import open_deck, clone_page, move_page
    with open_deck(path) as d:
        clone_page(d, 4, count=2)
        move_page(d, 9, 2)

Exit codes: 0 ok, 1 operation failed, 2 bad input / environment.
"""
from __future__ import annotations

import argparse
import sys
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


class DeckSession:
    """A thin context manager so callers do not hand-manage PowerPoint."""

    def __init__(self, path: str, save_on_exit: bool = True):
        self.path = str(Path(path).resolve())
        self.save_on_exit = save_on_exit
        self.drv = None
        self.pres = None

    def __enter__(self) -> "DeckSession":
        from ppt_driver import PowerPointDriver
        self.drv = PowerPointDriver()
        self.drv.start()
        self.pres = self.drv.open(self.path)
        return self

    def __exit__(self, exc_type, exc, tb) -> None:
        try:
            if self.pres is not None and self.save_on_exit and exc_type is None:
                self.drv.save(self.pres, self.path)
            if self.pres is not None:
                self.drv.close(self.pres)
        finally:
            self.drv.quit()


def open_deck(path: str) -> DeckSession:
    return DeckSession(path)


# --------------------------------------------------------------------------- #
# operations -- each returns a short human sentence
# --------------------------------------------------------------------------- #
def count(session: DeckSession) -> int:
    return int(session.pres.Slides.Count)


def list_pages(session: DeckSession) -> list[dict]:
    out = []
    for i in range(1, count(session) + 1):
        sl = session.pres.Slides(i)
        title = ""
        try:
            for shp in sl.Shapes:
                if shp.HasTextFrame and shp.TextFrame.HasText:
                    title = str(shp.TextFrame.TextRange.Text).replace("\r", " ").strip()
                    if title:
                        break
        except Exception:                       # noqa: BLE001
            pass
        out.append({"index": i, "shapes": int(sl.Shapes.Count),
                    "layout": _decode(getattr(getattr(sl, "CustomLayout", None), "Name", "")),
                    "title": title[:40]})
    return out


def _decode(value) -> str:
    try:
        return str(value)
    except Exception:                           # noqa: BLE001
        return ""


def add_blank_pages(session: DeckSession, layout: str | int, n: int = 1,
                    index: int | None = None) -> str:
    """Append/insert *n* empty slides that inherit the given layout.

    This is the one place a script legitimately creates several pages at once --
    but they are **empty page shells**, not built content.
    """
    if n < 1:
        raise ValueError("count must be >= 1")
    start = index if index is not None else count(session) + 1
    for k in range(n):
        session.drv.add_slide_from_layout(session.pres, layout, index=start + k)
    return f"added {n} blank page(s) from layout {layout!r} at {start}"


def clone_page(session: DeckSession, src: int, n: int = 1,
               after: bool = True) -> str:
    """Duplicate a slide (objects, animation and formatting come along).

    Uses ``Slide.Duplicate()`` rather than ``Copy()`` + ``Slides.Paste()``: the
    clipboard route fails intermittently ("Clipboard is empty") when the agent
    is not the foreground window, and a build must not depend on focus.
    """
    total = count(session)
    if not 1 <= src <= total:
        raise ValueError(f"index {src} out of range 1..{total}")
    cursor = src
    for _ in range(n):
        session.pres.Slides(cursor).Duplicate()
        cursor += 1                      # Duplicate inserts right after source
        if not after:
            session.pres.Slides(cursor).MoveTo(toPos=cursor - 1)
            cursor -= 1
    return f"cloned page {src} -> {n} copy(ies); deck now {count(session)} page(s)"


def move_page(session: DeckSession, src: int, dst: int) -> str:
    total = count(session)
    for i in (src, dst):
        if not 1 <= i <= total:
            raise ValueError(f"index {i} out of range 1..{total}")
    if src == dst:
        return f"page {src} already at {dst}"
    session.pres.Slides(src).MoveTo(toPos=dst)
    return f"moved page {src} -> {dst}"


def swap_pages(session: DeckSession, a: int, b: int) -> str:
    if a == b:
        return f"pages {a} and {b} are the same"
    # moving a forward shifts b; handle both directions explicitly
    if a < b:
        move_page(session, a, b)
        move_page(session, b - 1, a)
    else:
        move_page(session, a, b)
        move_page(session, b + 1, a)
    return f"swapped pages {a} and {b}"


def delete_page(session: DeckSession, index: int, n: int = 1) -> str:
    total = count(session)
    if not 1 <= index <= total:
        raise ValueError(f"index {index} out of range 1..{total}")
    if index + n - 1 > total:
        raise ValueError(f"cannot delete {n} pages from {index}; only {total} pages")
    for _ in range(n):
        session.pres.Slides(index).Delete()
    return f"deleted {n} page(s) starting at {index}"


def list_layouts(session: DeckSession) -> list[dict]:
    rows = session.drv.list_layouts(session.pres)
    usable = [r for r in rows if int(r.get("placeholder_count", 0)) > 0]
    return usable or rows


# --------------------------------------------------------------------------- #
# CLI
# --------------------------------------------------------------------------- #
def main(argv: list[str] | None = None) -> int:
    _force_utf8_stdout()
    ap = argparse.ArgumentParser(description="Page-level ops on an existing deck.")
    ap.add_argument("deck")
    sub = ap.add_subparsers(dest="cmd", required=True)

    sub.add_parser("list")
    sub.add_parser("layouts")

    p = sub.add_parser("add-blank")
    p.add_argument("--layout", required=True)
    p.add_argument("--count", type=int, default=1)
    p.add_argument("--index", type=int, default=None)

    p = sub.add_parser("clone")
    p.add_argument("--index", type=int, required=True)
    p.add_argument("--count", type=int, default=1)

    p = sub.add_parser("move")
    p.add_argument("--from", dest="src", type=int, required=True)
    p.add_argument("--to", dest="dst", type=int, required=True)

    p = sub.add_parser("swap")
    p.add_argument("--a", type=int, required=True)
    p.add_argument("--b", type=int, required=True)

    p = sub.add_parser("delete")
    p.add_argument("--index", type=int, required=True)
    p.add_argument("--count", type=int, default=1)

    args = ap.parse_args(argv)
    path = Path(args.deck)
    if not path.is_file():
        print(f"ERROR: {path} not found", file=sys.stderr)
        return 2

    try:
        with open_deck(str(path)) as d:
            if args.cmd == "list":
                for row in list_pages(d):
                    print(f"  {row['index']:>3}  shapes={row['shapes']:>3}  "
                          f"{row['layout'][:18]:18s}  {row['title']}")
                print(f"{count(d)} page(s)")
            elif args.cmd == "layouts":
                for row in list_layouts(d):
                    print(f"  {row.get('name', '?')[:28]:28s} "
                          f"placeholders={row.get('placeholder_count')}  "
                          f"kinds={row.get('placeholder_types')}")
            elif args.cmd == "add-blank":
                print(add_blank_pages(d, args.layout, args.count, args.index))
            elif args.cmd == "clone":
                print(clone_page(d, args.index, args.count))
            elif args.cmd == "move":
                print(move_page(d, args.src, args.dst))
            elif args.cmd == "swap":
                print(swap_pages(d, args.a, args.b))
            elif args.cmd == "delete":
                print(delete_page(d, args.index, args.count))
    except Exception as exc:                    # noqa: BLE001
        print(f"ERROR: {type(exc).__name__}: {exc}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
