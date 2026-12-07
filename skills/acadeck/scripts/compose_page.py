#!/usr/bin/env python
"""Resolve a page spec built from composable blocks into absolute geometry.

The deck is not "one template per page". It is *one grid + a block library*:
the palette and anchors never change, while the block combination changes every
page. That is what makes a restrained deck still feel rich.

This tool does three things:

1. ``--plan``   resolve blocks -> absolute rectangles (pt), print JSON
2. ``--verify`` check margins, overlaps, block count and per-page density
3. ``--draw``   render the resolved plan through ``ppt_driver`` (PowerPoint COM)

Only primitives the driver genuinely supports are drawn (text / plate / rule /
numeral); pictures, tables and OMML are reported as ``pending`` so the caller
knows what still has to be placed.

Usage
-----
    python compose_page.py --spec page4.json --plan
    python compose_page.py --spec page4.json --verify
    python compose_page.py --spec page4.json --draw --deck ../../output/deck.pptx --slide 4

Exit codes: 0 ok, 1 verification failure, 2 bad input.
"""
from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

DATA = Path(__file__).resolve().parent.parent / "data"
BLOCKS = DATA / "blocks.json"

TEXT_STYLES = {"title", "claim", "body", "numeral", "section_name", "caption",
               "table_header", "table_cell", "quote"}
DRAWABLE = {"text", "plate", "rule"}


def _force_utf8_stdout() -> None:
    for stream in (sys.stdout, sys.stderr):
        enc = (getattr(stream, "encoding", "") or "").lower().replace("-", "")
        if enc != "utf8":
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")  # type: ignore[union-attr]
            except (AttributeError, ValueError):
                pass


def load_blocks() -> dict:
    if not BLOCKS.is_file():
        raise SystemExit(f"ERROR: block library missing at {BLOCKS}")
    return json.loads(BLOCKS.read_text(encoding="utf-8"))


# --------------------------------------------------------------------------- #
# geometry
# --------------------------------------------------------------------------- #
def col_x(grid: dict, col: int, span: int) -> tuple[float, float]:
    """Column index/span -> (x, width) in points, inside the margin."""
    cw, gutter = grid["col_width_pt"], grid["gutter_pt"]
    x = grid["margin_pt"] + col * (cw + gutter)
    w = span * cw + (span - 1) * gutter
    return float(x), float(w)


def resolve(spec: dict, lib: dict) -> dict:
    """Turn a page spec into absolute rectangles.

    Spec shape::

        {"page": 4, "gap_pt": 12,
         "blocks": [
            {"id": "title-rail", "col": 3, "span": 6, "content": {"title": "装置与测量段"}},
            {"id": "figure-callouts", "col": 0, "span": 12, "y": 140}
         ]}

    A block without ``y`` is stacked under the previous one (plus ``gap_pt``).
    """
    grid = lib["grid"]
    styles = lib["styles"]
    by_id = {b["id"]: b for b in lib["blocks"]}
    list_layouts = lib.get("list_layouts", {})
    gap = float(spec.get("gap_pt", 12))
    y_cursor = float(grid["content_top_pt"])
    prims: list[dict] = []

    for item in spec.get("blocks", []):
        bid = item["id"]
        block = by_id.get(bid)
        if block is None:
            raise SystemExit(f"ERROR: unknown block {bid!r}; known: {sorted(by_id)}")

        x, w = col_x(grid, int(item.get("col", 3)), int(item.get("span", 6)))
        y = float(item.get("y", y_cursor))
        h = float(item.get("height_pt", block["height_pt"]))
        y_cursor = y + h + gap

        content = item.get("content") or {}
        for node in block["anatomy"]:
            fx, fy, fw, fh = node["box"]
            style_name = node.get("style", "body")
            style = styles.get(style_name, {}) if isinstance(style_name, str) else style_name
            role = node["role"]
            kind = "text"
            if role == "rule":
                kind = "rule"
            elif role == "band":
                kind = "plate"
            elif role in list_layouts:
                kind = "list"
            elif role == "table" and _table_data(content.get(role)) is not None:
                prim = {
                    "block": bid, "role": role, "kind": "table_group",
                    "x": round(x + fx * w, 2), "y": round(y + fy * h, 2),
                    "w": round(max(fw * w, 0.0), 2), "h": round(max(fh * h, 0.0), 2),
                    "style": style_name if isinstance(style_name, str) else "custom",
                    "size_pt": style.get("size_pt") if isinstance(style, dict) else None,
                    "role_color": style.get("color_role") if isinstance(style, dict) else None,
                    "bold": style.get("bold") if isinstance(style, dict) else None,
                    "align": style.get("align") if isinstance(style, dict) else None,
                    "text": None,
                }
                prims.extend(_expand_table(prim, node, _table_data(content.get(role)),
                                           styles))
                continue
            elif role in ("figure", "table", "equations", "tiles"):
                kind = "pending"

            prim = {
                "block": bid,
                "role": role,
                "kind": kind,
                "x": round(x + fx * w, 2),
                "y": round(y + fy * h, 2),
                "w": round(max(fw * w, 0.0), 2),
                "h": round(max(fh * h, 0.0), 2),
                "style": style_name if isinstance(style_name, str) else "custom",
                "size_pt": style.get("size_pt") if isinstance(style, dict) else None,
                "role_color": style.get("color_role") if isinstance(style, dict) else None,
                "bold": style.get("bold") if isinstance(style, dict) else None,
                "align": style.get("align") if isinstance(style, dict) else None,
                "text": content.get(role),
            }
            if kind == "rule":
                prim["h"] = max(prim["h"], 0.75)   # keep a hairline visible

            if kind == "list":
                prims.extend(_expand_list(prim, node, content.get(role),
                                          list_layouts[role], styles))
                continue
            prims.append(prim)

    return {
        "page": spec.get("page"),
        "canvas_pt": lib["grid"]["canvas_pt"],
        "margin_pt": lib["grid"]["margin_pt"],
        "blocks": [b["id"] for b in spec.get("blocks", [])],
        "primitives": prims,
    }


LIST_ROLE_KINDS = {"kpis", "items", "steps", "callouts"}


def _table_data(raw) -> dict | None:
    """Accept either {"headers": [...], "rows": [[...]]} or the same under "table"."""
    if isinstance(raw, dict):
        if raw.get("rows") or raw.get("headers"):
            return raw
    return None


def _expand_table(prim: dict, node: dict, data: dict, styles: dict) -> list[dict]:
    """Turn a three-line table into editable text cells plus three rules.

    A real PowerPoint table object is the alternative, but it brings its own
    default styling and fights the design system; text cells stay native and are
    trivial to re-align. Only the horizontal rules are drawn separately.
    """
    headers = [str(h) for h in (data.get("headers") or [])]
    rows = [[str(c) for c in row] for row in (data.get("rows") or [])]
    if not headers and not rows:
        return []

    ncols = max([len(headers)] + [len(r) for r in rows]) or 1
    weights = data.get("col_weights") or [1] * ncols
    if len(weights) != ncols:
        weights = [1] * ncols
    total_w = sum(weights) or ncols
    x0, y0, w, h = prim["x"], prim["y"], prim["w"], prim["h"]

    head_style = styles.get("table_head") or styles.get("body") or {}
    cell_style = styles.get("table_cell") or styles.get("annot") or styles.get("body") or {}

    nrow = len(rows) + (1 if headers else 0)
    if nrow == 0:
        return []
    row_h = h / nrow

    out: list[dict] = []
    xs, acc = [], x0
    for wt in weights:
        cw = w * wt / total_w
        xs.append((acc, cw))
        acc += cw

    def cell(level: int, col: int, text: str, style: dict, bold: bool) -> None:
        if not text:
            return
        cx, cw = xs[col]
        out.append({
            "block": prim["block"], "role": prim["role"], "kind": "text",
            "x": round(cx + 3, 2), "y": round(y0 + level * row_h, 2),
            "w": round(max(cw - 6, 1.0), 2), "h": round(row_h, 2),
            "style": "table_head" if bold else "table_cell",
            "size_pt": style.get("size_pt"), "role_color": style.get("color_role"),
            "bold": bool(bold), "align": "l" if col == 0 else style.get("align", "c"),
            "text": text, "vertical_anchor": "ctr",
        })

    line_index = 0
    if headers:
        for c in range(ncols):
            cell(0, c, headers[c] if c < len(headers) else "", head_style, True)
        line_index = 1
    for r, row in enumerate(rows):
        for c in range(ncols):
            cell(line_index + r, c, row[c] if c < len(row) else "", cell_style, False)

    # three rules: top, under the header, bottom
    for edge, y_frac in (("top", 0.0), ("header_bottom", 1.0), ("bottom", 1.0)):
        if not headers and edge == "header_bottom":
            continue
        y = y0 if edge == "top" else y0 + h
        if edge == "header_bottom":
            y = y0 + row_h
        width = 1.5 if edge in ("top", "bottom") else 1.0
        for spec_rule in node.get("rules", []):
            if spec_rule.get("edge") == edge:
                width = spec_rule.get("width_pt", width)
        out.append({
            "block": prim["block"], "role": f"{prim['role']}-{edge}", "kind": "rule",
            "x": round(x0, 2), "y": round(y, 2), "w": round(w, 2),
            "h": max(width, 0.75), "style": "rule",
            "size_pt": None, "role_color": "ink", "bold": False,
            "align": None, "text": None, "rule_width_pt": width,
        })
    return out


def _expand_list(prim: dict, node: dict, items, layout: dict, styles: dict) -> list[dict]:
    """Turn a list slot into one primitive group per item.

    A block that accepts "2-4 KPIs" is still text: it must resolve to concrete
    boxes, otherwise the block is an empty promise and the page renders sparse.
    """
    if not items:
        return []
    if isinstance(items, dict):
        items = [items]
    n = len(items)
    if n == 0:
        return []

    axis = layout.get("axis", "y")
    gap = float(layout.get("gap_pt", 10))
    parts = layout.get("parts", [])
    out: list[dict] = []

    for i, item in enumerate(items):
        if axis == "x":
            slot_w = (prim["w"] - gap * (n - 1)) / n
            sx, sy, sw, sh = prim["x"] + i * (slot_w + gap), prim["y"], slot_w, prim["h"]
        else:
            slot_h = (prim["h"] - gap * (n - 1)) / n
            sx, sy, sw, sh = prim["x"], prim["y"] + i * (slot_h + gap), prim["w"], slot_h

        if not isinstance(item, dict):
            item = {"text": str(item)}
        for part in parts:
            src = part["from"]
            text = item.get(src)
            if text is None and len(parts) == 1:
                text = item.get("text")
            if text is None:
                continue
            style_name = part["style"]
            style = styles.get(style_name, {})
            fx, fy, fw, fh = part["box"]
            out.append({
                "block": prim["block"], "role": f"{prim['role']}[{i}].{src}",
                "kind": "text",
                "x": round(sx + fx * sw, 2), "y": round(sy + fy * sh, 2),
                "w": round(fw * sw, 2), "h": round(fh * sh, 2),
                "style": style_name, "size_pt": style.get("size_pt"),
                "role_color": style.get("color_role"), "bold": style.get("bold"),
                "align": style.get("align"), "text": text,
            })
    return out


# --------------------------------------------------------------------------- #
# verification
# --------------------------------------------------------------------------- #
def overlaps(a: dict, b: dict, tol: float = 0.5) -> float:
    ix = max(0.0, min(a["x"] + a["w"], b["x"] + b["w"]) - max(a["x"], b["x"]))
    iy = max(0.0, min(a["y"] + a["h"], b["y"] + b["h"]) - max(a["y"], b["y"]))
    inter = ix * iy
    if inter <= tol:
        return 0.0
    smaller = min(a["w"] * a["h"], b["w"] * b["h"]) or 1.0
    return inter / smaller


def verify(plan: dict, lib: dict, strict: bool = False) -> list[str]:
    errs: list[str] = []
    grid = lib["grid"]
    cw, ch = grid["canvas_pt"]
    mg = grid.get("margins_pt") or {}
    m_left = float(mg.get("left", grid.get("margin_pt", 36)))
    m_right = float(mg.get("right", grid.get("margin_pt", 36)))
    m_top = float(mg.get("top", grid.get("margin_pt", 36)))
    m_bottom = float(mg.get("bottom", grid.get("margin_pt", 36)))
    page = plan.get("page")

    if len(plan["blocks"]) > 5:
        errs.append(f"p.{page}: {len(plan['blocks'])} blocks on one page (max 5) -- "
                    f"split into two physical slides and connect with Morph")

    families = []
    by_id = {b["id"]: b for b in lib["blocks"]}
    for bid in plan["blocks"]:
        families.append(by_id[bid]["family"])
    emph = [f for f in families if f == "emphasis"]
    if len(emph) > 1:
        errs.append(f"p.{page}: {len(emph)} emphasis blocks (max 1) -- main point becomes unclear")
    if not any(f in ("media", "data", "math") for f in families):
        msg = f"p.{page}: no media/data/math block -- this is a text-only page"
        (errs if strict else []).append(msg)

    for p in plan["primitives"]:
        if p["kind"] == "pending" or p["h"] <= 0:
            continue
        if p["x"] < m_left - 0.5:
            errs.append(f"p.{page}: {p['block']}.{p['role']} crosses the left margin "
                        f"(x={p['x']:.1f} < {m_left})")
        if p["y"] < m_top - 0.5:
            errs.append(f"p.{page}: {p['block']}.{p['role']} crosses the top margin "
                        f"(y={p['y']:.1f} < {m_top})")
        bleeds = ("figure-hero", "figure-callouts", "collage-grid")
        if p["x"] + p["w"] > cw - m_right + 0.5 and p["block"] not in bleeds:
            errs.append(f"p.{page}: {p['block']}.{p['role']} runs past the right margin "
                        f"({p['x'] + p['w']:.1f} > {cw - m_right})")
        if p["y"] + p["h"] > ch - m_bottom + 0.5:
            errs.append(f"p.{page}: {p['block']}.{p['role']} runs past the bottom margin "
                        f"({p['y'] + p['h']:.1f} > {ch - m_bottom})")

    texts = [p for p in plan["primitives"] if p["kind"] == "text"]
    for i, a in enumerate(texts):
        for b in texts[i + 1:]:
            r = overlaps(a, b)
            if r >= 0.15:
                errs.append(f"p.{page}: {a['block']}.{a['role']} overlaps "
                            f"{b['block']}.{b['role']} by {r * 100:.0f}%")
    return errs


# --------------------------------------------------------------------------- #
# drawing
# --------------------------------------------------------------------------- #
def draw(plan: dict, lib: dict, deck: str, slide_no: int, tokens: dict) -> None:
    """Render the drawable primitives through PowerPoint COM."""
    sys.path.insert(0, str(Path(__file__).resolve().parent))
    from ppt_driver import PowerPointDriver  # noqa: E402

    colors = tokens["colors"]

    def ole(hex_rgb: int) -> int:
        r = (hex_rgb >> 16) & 0xFF
        g = (hex_rgb >> 8) & 0xFF
        b = hex_rgb & 0xFF
        return (b << 16) | (g << 8) | r

    def color_of(role: str | None) -> int | None:
        """Theme colours are "#RRGGBB" strings; COM wants OLE (BGR) ints."""
        if not role:
            return None
        raw = colors.get(role)
        if raw is None:
            return None
        if isinstance(raw, int):          # tolerate legacy decimal tables
            return raw
        return ole(int(str(raw).lstrip("#"), 16))

    with PowerPointDriver() as drv:
        pres = drv.open(deck)
        slide = pres.Slides(int(slide_no))
        for p in plan["primitives"]:
            if p["kind"] == "pending":
                print(f"  pending  {p['block']}.{p['role']}  ({p['w']:.0f}x{p['h']:.0f} pt)")
                continue
            if p["kind"] == "plate":
                shp = drv.add_shape(slide, 5, p["x"], p["y"], max(p["w"], 1), max(p["h"], 1),
                                    fill_rgb=ole(color_of(p["role_color"]) or tokens["colors"]["accent"]),
                                    line_visible=False)
                shp.Fill.Transparency = 0.93
                shp.ZOrder(1)
                continue
            if p["kind"] == "rule":
                shp = drv.add_shape(slide, 1, p["x"], p["y"], max(p["w"], 1), max(p["h"], 0.75),
                                    fill_rgb=ole(color_of(p["role_color"]) or tokens["colors"]["accent"]),
                                    line_visible=False)
                shp.ZOrder(2)
                continue
            if not p.get("text"):
                continue
            drv.add_textbox(slide, p["x"], p["y"], p["w"], p["h"], text=str(p["text"]),
                            cn_font=tokens["fonts"]["cn"], en_font=tokens["fonts"]["en"],
                            size=float(p["size_pt"] or 20),
                            bold=bool(p["bold"]),
                            rgb=ole(color_of(p["role_color"]) or tokens["colors"]["ink"]),
                            autofit=False)
        drv.save(pres, deck)
        drv.close(pres)


def main(argv: list[str] | None = None) -> int:
    _force_utf8_stdout()
    ap = argparse.ArgumentParser(description="Compose a page from acadeck blocks.")
    ap.add_argument("--spec", required=True, help="page spec json")
    ap.add_argument("--plan", action="store_true", help="print resolved geometry")
    ap.add_argument("--verify", action="store_true", help="check margins/overlaps/rules")
    ap.add_argument("--strict", action="store_true", help="treat text-only pages as errors")
    ap.add_argument("--draw", action="store_true", help="render into an existing deck")
    ap.add_argument("--deck", help="target .pptx (for --draw)")
    ap.add_argument("--slide", type=int, help="1-based slide index (for --draw)")
    ap.add_argument("--tokens", default=None, help="json with colors/fonts for drawing")
    args = ap.parse_args(argv)

    lib = load_blocks()
    spec_path = Path(args.spec)
    try:
        spec = json.loads(spec_path.read_text(encoding="utf-8"))
    except FileNotFoundError:
        print(f"ERROR: {spec_path} not found", file=sys.stderr)
        return 2
    except json.JSONDecodeError as exc:
        print(f"ERROR: {spec_path} is not valid JSON: {exc}", file=sys.stderr)
        return 2

    plan = resolve(spec, lib)

    if args.plan:
        print(json.dumps(plan, ensure_ascii=False, indent=2))

    if args.verify or not (args.plan or args.draw):
        errs = verify(plan, lib, strict=args.strict)
        for e in errs:
            print(f"[ERROR] {e}")
        if not errs:
            print(f"p.{plan['page']}: {len(plan['blocks'])} blocks, "
                  f"{len(plan['primitives'])} primitives -- clean")
        if errs:
            return 1

    if args.draw:
        if not args.deck or not args.slide:
            print("ERROR: --draw needs --deck and --slide", file=sys.stderr)
            return 2
        tokens_path = Path(args.tokens) if args.tokens else DATA / "theme.example.json"
        tokens = json.loads(tokens_path.read_text(encoding="utf-8"))
        draw(plan, lib, args.deck, args.slide, tokens)
        print(f"drawn p.{plan['page']} into {args.deck} slide {args.slide}")

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
