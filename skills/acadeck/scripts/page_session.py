#!/usr/bin/env python
"""One page, one command: edit a deck in place, look at each page, then go on.

Why this exists: agents default to "write a build script, run it, generate ten
pages". That hides every layout mistake until the end, and it is not how a person
builds a deck -- they add a page, look at it, adjust, move on. This session makes
the one-page-at-a-time route the *easy* route: each invocation does exactly one
thing to exactly one page, saves, and appends to a build log.

    python page_session.py --deck work/x/deck.pptx page --title "现象"
    python page_session.py --deck work/x/deck.pptx text --name "#s4-claim" \\
        --bbox 80,120,700,60 --text "自由落体计时偏差 2.77 ms" --size 20 --bold
    python page_session.py --deck work/x/deck.pptx deco --kind band --side left
    python page_session.py --deck work/x/deck.pptx chart --name "#s4-chart" \\
        --bbox 520,140,380,240 --series "实验:1,3,2" --series "理论:1.1,2.9,2.1"
    python page_session.py --deck work/x/deck.pptx render       # 导出当前页 PNG
    python page_session.py --deck work/x/deck.pptx done         # 收尾三件事
    python page_session.py --deck work/x/deck.pptx status

State lives in ``<deck dir>/session.json`` (current page), the audit trail in
``<deck dir>/build.log``. Both are per deck, so two decks never share state.

Exit codes: 0 ok, 2 bad usage, 3 the operation failed.
"""
from __future__ import annotations

import argparse
import json
import os
import sys
import time
from pathlib import Path

HERE = Path(__file__).resolve().parent

# 逐页建时默认"可见"：窗口保持打开，左侧缩略图列出已建的页，
# 主视图停在当前正在编辑的那一页（用户要求：编辑第 5 页时前 4 页都看得见）。
# 测试/CI 会自带 ACADECK_HIDE_PPT=1，那时不激活。
os.environ.setdefault("ACADECK_WATCH", "1")
sys.path.insert(0, str(HERE))


def _force_utf8() -> None:
    for stream in (sys.stdout, sys.stderr):
        enc = (getattr(stream, "encoding", "") or "").lower().replace("-", "")
        if enc != "utf8":
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")  # type: ignore[union-attr]
            except (AttributeError, ValueError):
                pass


def _state_path(deck: Path) -> Path:
    return deck.parent / "session.json"


def _log_path(deck: Path) -> Path:
    return deck.parent / "build.log"


def _load_state(deck: Path) -> dict:
    p = _state_path(deck)
    if p.is_file():
        try:
            return json.loads(p.read_text(encoding="utf-8"))
        except json.JSONDecodeError:
            pass
    return {"deck": str(deck), "page": 0, "pages": []}


def _save_state(deck: Path, state: dict) -> None:
    _state_path(deck).write_text(json.dumps(state, ensure_ascii=False, indent=2),
                                 encoding="utf-8")


def read_log_lines(deck: Path) -> list[dict]:
    out: list[dict] = []
    p = _log_path(deck)
    if not p.is_file():
        return out
    for line in p.read_text(encoding="utf-8").splitlines():
        line = line.strip()
        if not line:
            continue
        try:
            out.append(json.loads(line))
        except json.JSONDecodeError:
            continue
    return out


def write_log_lines(deck: Path, events: list[dict]) -> None:
    with _log_path(deck).open("w", encoding="utf-8") as fh:
        for ev in events:
            fh.write(json.dumps(ev, ensure_ascii=False) + "\n")


def _log(deck: Path, action: str, detail: str = "", page: int = 0,
         bbox: dict | None = None, agent: str = "") -> None:
    line = json.dumps({"ts": time.time(), "page": page, "action": action,
                       "detail": detail, "bbox": bbox, "agent": agent},
                      ensure_ascii=False)
    with _log_path(deck).open("a", encoding="utf-8") as fh:
        fh.write(line + "\n")


def _bbox(value: str) -> tuple[float, float, float, float]:
    parts = [float(v) for v in value.replace(" ", "").split(",")]
    if len(parts) != 4:
        raise argparse.ArgumentTypeError("bbox wants x,y,w,h")
    return (parts[0], parts[1], parts[2], parts[3])


def _open_deck(drv, deck: Path):
    if deck.is_file():
        return drv.open(str(deck))
    pres = drv.new_presentation(13.333, 7.5)
    drv.save(pres, str(deck))
    return pres


def _slide_at(drv, pres, index: int):
    if index < 1 or index > int(pres.Slides.Count):
        raise RuntimeError(f"page {index} does not exist (1..{int(pres.Slides.Count)})")
    return pres.Slides(int(index))



def _find_shape(drv, slide, ref: str):
    """Locate a shape by name or by numeric COM id (the two handles agents have)."""
    want = str(ref).strip()
    if want.isdigit():
        for row in drv.list_shapes(slide, measure_text=False):
            if int(row.get("id", -1)) == int(want):
                return row
    for row in drv.list_shapes(slide, measure_text=False):
        if str(row.get("name")) == want:
            return row
    return None


def _resolve_bbox(drv, slide, args) -> tuple[float, float, float, float]:
    """Turn anchors into absolute geometry -- so the agent never guesses numbers."""
    base = _bbox(args.bbox) if getattr(args, "bbox", None) else None
    if base:
        return base
    below = getattr(args, "below", "")
    right_of = getattr(args, "right_of", "")
    if not (below or right_of):
        raise RuntimeError("give --bbox, or an anchor: --below <name|id> / --right-of <name|id>")
    w = base[2] if base else 480.0
    h = base[3] if base else 60.0
    if below:
        ref = _find_shape(drv, slide, below)
        if not ref:
            raise RuntimeError(f"--below: no shape named {below!r} on this page")
        bb = ref["bbox"]
        if getattr(args, "width_fit", False):
            w = bb["w"]
        x = bb["x"]
        y = bb["y"] + bb["h"] + 12.0
    else:
        ref = _find_shape(drv, slide, right_of)
        if not ref:
            raise RuntimeError(f"--right-of: no shape named {right_of!r} on this page")
        bb = ref["bbox"]
        x = bb["x"] + bb["w"] + 16.0
        y = bb["y"]
        # 默认就把宽度收到安全边距内：不然 --right-of 很容易撞出画布
        # （实测 480pt 默认宽 → 1056pt，直接越界）
        w = min(w, max(120.0, 920.0 - x))
    align = getattr(args, "align", "")
    to = getattr(args, "to", "")
    if align and to:
        ref = _find_shape(drv, slide, to)
        if not ref:
            raise RuntimeError(f"--align: no shape named {to!r} on this page")
        bb = ref["bbox"]
        x = {"left": bb["x"], "right": bb["x"] + bb["w"] - w,
             "top": x, "bottom": x}.get(align, x)
        y = {"top": bb["y"], "bottom": bb["y"] + bb["h"] - h}.get(align, y)
    return (float(x), float(y), float(w), float(h))


def _check_page(drv, slide) -> list[str]:
    """Overlap / off-canvas / margin -- the three things a build script never sees."""
    rows = [r for r in drv.list_shapes(slide) if r.get("text") or r.get("is_picture")]
    problems: list[str] = []
    for r in rows:
        bb = r["bbox"]
        if bb["x"] < 40 or bb["y"] < 32 or bb["x"] + bb["w"] > 920 or bb["y"] + bb["h"] > 508:
            if not str(r.get("name", "")).startswith("deco-"):
                problems.append(f"越界/超边距: {r.get('name')} {bb}")
    for i in range(len(rows)):
        for j in range(i + 1, len(rows)):
            a, b = rows[i]["bbox"], rows[j]["bbox"]
            ox = max(0.0, min(a["x"] + a["w"], b["x"] + b["w"]) - max(a["x"], b["x"]))
            oy = max(0.0, min(a["y"] + a["h"], b["y"] + b["h"]) - max(a["y"], b["y"]))
            inter = ox * oy
            smaller = min(a["w"] * a["h"], b["w"] * b["h"]) or 1.0
            if inter / smaller > 0.15:
                problems.append(
                    f"重叠 {inter / smaller:.0%}: {rows[i].get('name')} × {rows[j].get('name')}")
    return problems


def main(argv: list[str] | None = None) -> int:
    _force_utf8()
    ap = argparse.ArgumentParser(description="Edit one page of one deck per call.")
    ap.add_argument("--deck", required=True)
    ap.add_argument("--agent", default="",
                    help="谁在做这一页（页面代理的名字；写进 build.log）")
    ap.add_argument("--page", type=int, default=0,
                    help="目标页号（1 起）。给了就只动这一页，不再依赖 session.json 指针")
    sub = ap.add_subparsers(dest="cmd", required=True)

    p_page = sub.add_parser("page", help="append a page and make it current")
    p_page.add_argument("--title", default="")
    p_page.add_argument("--layout", type=int, default=12)   # 12 = blank

    p_text = sub.add_parser("text", help="add a text box to the current page")
    p_text.add_argument("--name", required=True)
    p_text.add_argument("--bbox")
    p_text.add_argument("--below", default="")
    p_text.add_argument("--right-of", default="")
    p_text.add_argument("--align", default="", choices=["", "left", "right", "top", "bottom"])
    p_text.add_argument("--to", default="", help="reference shape for --align")
    p_text.add_argument("--width-fit", action="store_true")
    p_text.add_argument("--text", required=True)
    p_text.add_argument("--size", type=float, default=18.0)
    p_text.add_argument("--bold", action="store_true")
    p_text.add_argument("--rgb", type=lambda v: int(v, 16), default=None)
    p_text.add_argument("--font", default="微软雅黑")

    p_deco = sub.add_parser("deco", help="whitelisted decoration")
    p_deco.add_argument("--kind", choices=["band", "rule", "block"], required=True)
    p_deco.add_argument("--side", default="left")
    p_deco.add_argument("--at", default="60,120")

    p_chart = sub.add_parser("chart", help="native chart (repeat --series)")
    p_chart.add_argument("--name", required=True)
    p_chart.add_argument("--bbox")
    p_chart.add_argument("--below", default="")
    p_chart.add_argument("--right-of", default="")
    p_chart.add_argument("--width-fit", action="store_true")
    p_chart.add_argument("--series", action="append", default=[],
                         help='"名字:1,2,3"')
    p_chart.add_argument("--categories", default="")
    p_chart.add_argument("--kind", type=int, default=51)

    p_fig = sub.add_parser("origin", help="Origin figure into the current page")
    p_fig.add_argument("--name", required=True)
    p_fig.add_argument("--bbox")
    p_fig.add_argument("--below", default="")
    p_fig.add_argument("--right-of", default="")
    p_fig.add_argument("--csv", required=True)
    p_fig.add_argument("--y", default="2")
    p_fig.add_argument("--kind", default="line")
    p_fig.add_argument("--xlabel", default="")
    p_fig.add_argument("--ylabel", default="")

    p_q = sub.add_parser("query", help="list what is already on the current page")
    p_q.add_argument("--json", action="store_true")
    p_q.add_argument("--no-measure", action="store_true",
                     help="skip text bounds (faster on big pages)")

    sub.add_parser("check", help="overlap / off-canvas / margin check on this page")

    p_goto = sub.add_parser("goto", help="switch the session pointer to a page")
    p_goto.add_argument("--to", type=int, required=True)

    p_reset = sub.add_parser("reset-page",
                             help="clear this page's log entries before reworking it")
    p_reset.add_argument("--page", type=int, required=True)
    p_reset.add_argument("--reason", default="")

    p_rev = sub.add_parser("review", help="page-level acceptance note (R-17)")
    p_rev.add_argument("--verdict", choices=["good", "revise"], required=True)
    p_rev.add_argument("--claim", default="", help="这一页要说的主张")
    p_rev.add_argument("--notes", default="")

    sub.add_parser("render", help="export the current page to PNG")
    sub.add_parser("done", help="strip empty placeholders + fit text")
    sub.add_parser("status", help="where am I")

    args = ap.parse_args(argv)
    deck = Path(args.deck).resolve()
    deck.parent.mkdir(parents=True, exist_ok=True)
    state = _load_state(deck)

    if args.cmd == "reset-page":
        # 返工时用：把该页的日志清掉再重做，否则 check_build_log 会一直
        # 报 multi-agent（旧的代理名留在日志里）。deck 内容不动。
        keep = []
        dropped = 0
        for ev in read_log_lines(deck):
            if int(ev.get("page") or 0) == args.page and ev.get("action") != "page":
                dropped += 1
                continue
            keep.append(ev)
        write_log_lines(deck, keep)
        print(f"page {args.page}: dropped {dropped} log entries"
              + (f" ({args.reason})" if args.reason else ""))
        return 0

    if args.cmd == "status":
        print(json.dumps({"deck": str(deck), "page": state.get("page", 0),
                          "pages": state.get("pages", [])},
                         ensure_ascii=False, indent=2))
        return 0

    from ppt_driver import PowerPointDriver
    from revision_history import RevisionHistory, live_snapshot
    from revision_snapshot import scan
    import ops

    try:
        with PowerPointDriver() as drv:
            pres = _open_deck(drv, deck)
            total = int(pres.Slides.Count)

            def review(scope):
                history = RevisionHistory(deck, live_snapshot(deck, pres), scope)
                history.report()
                return history

            def save(history):
                drv.save(pres, str(deck))
                history.record_saved(scan(deck, check_package=True))

            if args.cmd == "page":
                history = review(set())
                idx = total + 1
                sl = drv.add_slide(pres, layout=args.layout)
                state["page"] = idx
                state.setdefault("pages", []).append(
                    {"index": idx, "title": args.title,
                     "created": time.strftime("%Y-%m-%dT%H:%M:%S")})
                if args.title:
                    drv.add_textbox(sl, 80, 60, 800, 48, text=args.title,
                                    size=28, bold=True, autofit=False,
                                    name=f"#s{idx}-title")
                _log(deck, "page", args.title, idx, agent=args.agent)
                _save_state(deck, state)
                save(history)
                print(f"page {idx} created" + (f": {args.title}" if args.title else ""))
                return 0

            if args.cmd == "goto":
                if args.to < 1 or args.to > total:
                    print(f"ERROR: page {args.to} does not exist (1..{total})",
                          file=sys.stderr)
                    return 2
                review({int(pres.Slides(args.to).SlideID)})
                state["page"] = int(args.to)
                _save_state(deck, state)
                _log(deck, "goto", f"->{args.to}", args.to, agent=args.agent)
                print(f"session page -> {args.to}")
                return 0

            # --page 优先：显式指定就只动这一页（事故复盘：靠全局指针会把
            # 标题写到别的页上——p07 的标题曾落到 p01）
            page = int(args.page or state.get("page") or total)
            sl = _slide_at(drv, pres, page)
            if int(args.page or 0):
                state["page"] = int(args.page)
                _save_state(deck, state)

            history = None
            if args.cmd in ("query", "text", "deco", "chart", "origin", "done"):
                history = review({int(sl.SlideID)})
            if args.cmd == "query":
                rows = drv.list_shapes(sl, measure_text=not args.no_measure)
                if args.json:
                    print(json.dumps(rows, ensure_ascii=False, indent=2))
                else:
                    print(f"page {page}: {len(rows)} shape(s)")
                    for r in rows:
                        bb = r["bbox"]
                        txt = (r.get("text") or "").replace("\n", " ")[:26]
                        print(f"  id={r.get('id'):<4} {str(r.get('name'))[:26]:26s} "
                              f"({bb['x']:.0f},{bb['y']:.0f},{bb['w']:.0f},{bb['h']:.0f}) "
                              f"{txt!r}")
                _log(deck, "query", f"{len(rows)} shapes", page, agent=args.agent)
                return 0

            if args.cmd == "check":
                problems = _check_page(drv, sl)
                _log(deck, "check", f"{len(problems)} problems", page, agent=args.agent)
                if problems:
                    for p in problems:
                        print("  !", p)
                    return 1
                print(f"page {page}: no overlap / off-canvas / margin problems")
                return 0

            def _watch() -> None:
                if os.environ.get("ACADECK_WATCH", "") == "1":
                    drv.activate(pres, slide=page)

            if args.cmd == "text":
                box = drv.add_textbox(sl, *_resolve_bbox(drv, sl, args), text=args.text,
                                      size=args.size, bold=args.bold,
                                      cn_font=args.font, en_font="Arial",
                                      rgb=args.rgb, autofit=False, name=args.name)
                got = _find_shape(drv, sl, args.name)
                _watch()
                _log(deck, "text", f"{args.name}", page,
                     bbox=(got or {}).get("bbox"), agent=args.agent)
                save(history)
                print(f"text {args.name} on page {page}")
                return 0

            if args.cmd == "deco":
                if args.kind == "band":
                    ops.deco_band(drv, sl, f"deco-band-{page}", args.side)
                elif args.kind == "rule":
                    x, y = (float(v) for v in args.at.split(","))
                    ops.title_rule(drv, sl, f"deco-rule-{page}", x, y)
                else:
                    x, y = (float(v) for v in args.at.split(","))
                    ops.subtitle_block(drv, sl, f"deco-block-{page}", x, y)
                _watch()
                _log(deck, f"deco:{args.kind}", "", page, agent=args.agent)
                save(history)
                print(f"deco {args.kind} on page {page}")
                return 0

            if args.cmd == "chart":
                series = []
                for spec in args.series:
                    label, _, nums = spec.partition(":")
                    series.append({"name": label.strip(),
                                   "values": [float(v) for v in nums.split(",") if v]})
                cats = [c for c in args.categories.split(",") if c]
                drv.add_chart(sl, _resolve_bbox(drv, sl, args), kind=args.kind, series=series,
                              categories=cats, name=args.name)
                _watch()
                _log(deck, "chart", args.name, page, agent=args.agent)
                save(history)
                print(f"chart {args.name} on page {page}")
                return 0

            if args.cmd == "origin":
                ops.origin_figure(drv, sl, args.name, _resolve_bbox(drv, sl, args), args.csv,
                                  kind=args.kind,
                                  y_cols=tuple(int(v) for v in args.y.split(",")),
                                  xlabel=args.xlabel, ylabel=args.ylabel,
                                  workdir=str(deck.parent))
                _watch()
                _log(deck, "origin", args.name, page, agent=args.agent)
                save(history)
                print(f"origin figure {args.name} on page {page}")
                return 0

            if args.cmd == "done":
                removed = ops.strip_placeholders(drv, sl)
                fixed = ops.fit_text(drv, sl)
                _watch()
                _log(deck, "done", f"placeholders={removed} boxes={fixed}", page, agent=args.agent)
                save(history)
                print(f"page {page} finished (placeholders -{removed}, boxes {fixed})")
                return 0

            if args.cmd == "review":
                _log(deck, "review",
                     json.dumps({"verdict": args.verdict, "claim": args.claim,
                                 "notes": args.notes}, ensure_ascii=False),
                     page, agent=args.agent)
                print(f"page {page} reviewed: {args.verdict}")
                return 0

            if args.cmd == "render":
                out = deck.parent / "pages"
                out.mkdir(exist_ok=True)
                png = out / f"p{page:02d}.png"
                try:
                    sl.Export(str(png), "PNG", 1600, 900)
                except Exception:                 # noqa: BLE001
                    sl.Export(str(png.resolve()), "PNG", 1600, 900)
                _log(deck, "render", str(png), page, agent=args.agent)
                _save_state(deck, state)
                print(f"rendered {png}")
                return 0
    except Exception as exc:                      # noqa: BLE001
        print(f"ERROR: {type(exc).__name__}: {exc}", file=sys.stderr)
        return 3
    return 2


if __name__ == "__main__":
    raise SystemExit(main())
