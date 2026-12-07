#!/usr/bin/env python
"""Diff two deck snapshots and say what the human actually changed.

Why this exists
---------------
``snapshot_deck.py`` freezes a deck into text; this tool compares two freezes.
It is the read-back half of the "pptx is the source of truth" contract
(``references/18-native-roundtrip.md``): after the user edits the deck in
PowerPoint, the S6.5 loop must answer *which element changed, and from what to
what* -- not "regenerate and hope".

Compared with ``reconcile_deck.py`` (which diffs two .pptx directly, page by
page) this is **element level and pairing-aware**:

* every element is paired individually, and the pairing method is reported
  (``by_id`` / ``by_name`` / ``by_position``), because "PowerPoint renamed the
  shape" must not read as "delete + create";
* it compares **snapshots**, so the baseline does not have to be a deck that
  still exists on disk.

Pairing order (git's rule: exact match first, similarity second, the rest is
add/delete):

1. ``by_id``        -- same ``shape_id`` (stable across a normal edit);
2. ``by_name``      -- id changed but the name survived (the common case: the
   user's copy was re-saved by PowerPoint);
3. ``by_position``  -- same page, nearest bbox centre, within
   ``--max-pair-pt`` (default: 25% of the canvas diagonal). Beyond that a shape
   is reported as removed + added, which is the honest reading of "this is not
   the same object any more".

A paired element is then reported in ``moved`` (geometry delta >=
``--move-tol-pt``, resize included), ``changed`` (text / style / kind / name) or
both -- one element can legitimately be in both lists.

What comes out
--------------
Four lists -- ``added`` / ``removed`` / ``moved`` / ``changed`` -- and every
entry carries ``page``, ``shape_id``, ``name``, the pairing method and the
concrete ``from → to`` values. ``page`` is the page on the side that *owns* the
element: the new deck for added / moved / changed, the old one for removed
(which also carries ``page_new`` so the current page number is never lost).
Page counts that changed entirely are reported as ``slides_added`` /
``slides_removed`` rather than as a pile of element deletions.

Page level: pages are paired by content similarity (shape-name Jaccard x 0.65 +
text ratio x 0.35, the same metric ``reconcile_deck.py`` uses), and pages that
stay unpaired in an equal-count deck fall back to the same index. That keeps a
reordered deck from being reported as "everything changed".

Usage
-----
    python diff_deck.py --old work/p08/snap_before.json --new work/p08/snap_after.json
    python diff_deck.py --old a.json --new b.json --md diff.md --json diff.json

Exit codes: 0 no differences, 0 differences found (this is a tool, not a gate),
2 an input is missing or is not a snapshot.
"""
from __future__ import annotations

import argparse
import difflib
import json
import math
import sys
from pathlib import Path

SCHEMA = "acadeck.deck-diff/1"
MOVE_TOL_PT = 0.5
PAGE_THRESHOLD = 0.5
TEXT_PREVIEW = 160


class InputError(Exception):
    """A snapshot could not be read."""


def _force_utf8_stdout() -> None:
    for stream in (sys.stdout, sys.stderr):
        enc = (getattr(stream, "encoding", "") or "").lower().replace("-", "")
        if enc != "utf8":
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")  # type: ignore[union-attr]
            except (AttributeError, ValueError):
                pass


def load_snapshot(path: Path) -> dict:
    if not path.is_file():
        raise InputError(f"no such snapshot: {path}")
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError) as exc:
        raise InputError(f"cannot read {path}: {exc}") from exc
    if not isinstance(data, dict) or not isinstance(data.get("slides"), list):
        raise InputError(f"{path} is not a deck snapshot (no 'slides' list); "
                         f"make it with snapshot_deck.py")
    return data


# --------------------------------------------------------------------------- #
# page pairing
# --------------------------------------------------------------------------- #
def elements_of(page: dict) -> list[dict]:
    return list(page.get("elements") or [])


def page_text(page: dict) -> str:
    return " ".join((e.get("text") or "") for e in elements_of(page))


def page_similarity(old: dict, new: dict) -> float:
    """Same metric as reconcile_deck: names are the strong signal, text weaker."""
    a, b = {e.get("name") for e in elements_of(old)}, {e.get("name") for e in elements_of(new)}
    if not a and not b:
        name_score = 1.0
    elif not a or not b:
        name_score = 0.0
    else:
        name_score = len(a & b) / len(a | b)
    text_score = difflib.SequenceMatcher(None, page_text(old), page_text(new)).ratio()
    return round(0.65 * name_score + 0.35 * text_score, 4)


def pair_pages(old: list[dict], new: list[dict], threshold: float) -> tuple[list[dict], list[int], list[int]]:
    """``(pairs, added_new_pages, removed_old_pages)``; indices are 1-based.

    A pair is ``{"old": i, "new": j, "method": ..., "score": ...}``.
    """
    candidates = []
    for j, nb in enumerate(new, 1):
        for i, ob in enumerate(old, 1):
            score = page_similarity(ob, nb)
            if score >= threshold:
                candidates.append((score, -abs(i - j), j, i))
    candidates.sort(reverse=True)

    pairs: list[dict] = []
    used_old: set[int] = set()
    used_new: set[int] = set()
    for score, _tie, j, i in candidates:
        if j in used_new or i in used_old:
            continue
        pairs.append({"old": i, "new": j, "method": "by_similarity", "score": score})
        used_new.add(j)
        used_old.add(i)

    # Equal-length decks whose content was rewritten (or that hold empty pages)
    # have nothing above the threshold. Falling back to the same index there is
    # better than reporting every page as deleted and re-added.
    if len(old) == len(new):
        for idx in range(1, len(new) + 1):
            if idx in used_new or idx in used_old:
                continue
            pairs.append({"old": idx, "new": idx, "method": "by_position",
                          "score": page_similarity(old[idx - 1], new[idx - 1])})
            used_new.add(idx)
            used_old.add(idx)

    pairs.sort(key=lambda p: p["new"])
    added = [j for j in range(1, len(new) + 1) if j not in used_new]
    removed = [i for i in range(1, len(old) + 1) if i not in used_old]
    return pairs, added, removed


# --------------------------------------------------------------------------- #
# element pairing
# --------------------------------------------------------------------------- #
def bbox_center(el: dict) -> tuple[float, float] | None:
    box = el.get("bbox")
    if not box or len(box) != 4:
        return None
    return (box[0] + box[2] / 2.0, box[1] + box[3] / 2.0)


def center_distance(a: dict, b: dict) -> float | None:
    ca, cb = bbox_center(a), bbox_center(b)
    if ca is None or cb is None:
        return None
    return round(math.hypot(ca[0] - cb[0], ca[1] - cb[1]), 2)


def _group(els: list[dict], key) -> dict:
    out: dict = {}
    for el in els:
        k = key(el)
        if k is None:
            continue
        out.setdefault(k, []).append(el)
    return out


def _pair_by_key(old: list[dict], new: list[dict], key, method: str
                 ) -> tuple[list[dict], list[dict], list[dict]]:
    """Pair on an exact key; duplicate keys fall back to nearest centre.

    Returns ``(pairs, leftover_old, leftover_new)`` so the next rule only sees
    what the previous one could not explain.
    """
    out: list[dict] = []
    g_old, g_new = _group(old, key), _group(new, key)
    for k in sorted(set(g_old) & set(g_new), key=str):
        cands_old, cands_new = g_old[k], g_new[k]
        if len(cands_old) == 1 and len(cands_new) == 1:
            matched = [(cands_old[0], cands_new[0], center_distance(cands_old[0], cands_new[0]))]
        else:
            # Duplicate key (two "TextBox 1", or PowerPoint reusing a name):
            # pair every one of them, nearest centre first, instead of letting
            # the leftovers fall through to by_position and look like add/delete.
            scored = []
            for a in cands_old:
                for b in cands_new:
                    dist = center_distance(a, b)
                    scored.append((dist if dist is not None else 1e9, a, b))
            scored.sort(key=lambda t: (t[0], str(t[1].get("shape_id"))))
            taken_o: set[int] = set()
            taken_n: set[int] = set()
            matched = []
            for dist, a, b in scored:
                if id(a) in taken_o or id(b) in taken_n:
                    continue
                taken_o.add(id(a))
                taken_n.add(id(b))
                matched.append((a, b, None if dist == 1e9 else dist))
        for one, two, dist in matched:
            out.append({"old": one, "new": two, "method": method, "distance": dist})
    used_old = {id(p["old"]) for p in out}
    used_new = {id(p["new"]) for p in out}
    rest_old = [e for e in old if id(e) not in used_old]
    rest_new = [e for e in new if id(e) not in used_new]
    return out, rest_old, rest_new


def pair_elements(old: list[dict], new: list[dict],
                  max_pair_pt: float) -> tuple[list[dict], list[dict], list[dict]]:
    """``(pairs, added, removed)`` in the documented order id -> name -> position."""
    pairs, rest_old, rest_new = _pair_by_key(
        old, new, lambda e: e.get("shape_id") if e.get("shape_id") not in (None, -1) else None,
        "by_id")
    more, rest_old, rest_new = _pair_by_key(rest_old, rest_new, lambda e: e.get("name") or None,
                                            "by_name")
    pairs += more

    # by_position: greedy nearest centre among whatever is left.
    scored = []
    for a in rest_old:
        for b in rest_new:
            dist = center_distance(a, b)
            if dist is not None and dist <= max_pair_pt:
                scored.append((dist, a, b))
    scored.sort(key=lambda t: (t[0], str(t[1].get("shape_id"))))
    taken_old: set[int] = set()
    taken_new: set[int] = set()
    for dist, a, b in scored:
        if id(a) in taken_old or id(b) in taken_new:
            continue
        taken_old.add(id(a))
        taken_new.add(id(b))
        pairs.append({"old": a, "new": b, "method": "by_position", "distance": dist})

    added = [e for e in rest_new if id(e) not in taken_new]
    removed = [e for e in rest_old if id(e) not in taken_old]
    return pairs, added, removed


# --------------------------------------------------------------------------- #
# classification
# --------------------------------------------------------------------------- #
def geometry_delta(old: dict, new: dict, tol: float) -> dict | None:
    ob, nb = old.get("bbox"), new.get("bbox")
    if not ob or not nb:
        return None                      # geometry inherited from the layout: unknown
    delta = [round(nb[i] - ob[i], 2) for i in range(4)]
    if max(abs(d) for d in delta) < tol:
        return None
    return {"dx_pt": delta[0], "dy_pt": delta[1], "dw_pt": delta[2], "dh_pt": delta[3],
            "from_bbox": ob, "to_bbox": nb}


def _short(text: str) -> str:
    text = (text or "").replace("\n", " ⏎ ")
    return text if len(text) <= TEXT_PREVIEW else text[:TEXT_PREVIEW] + "…"


def content_changes(old: dict, new: dict) -> list[dict]:
    """Text / style / kind / name differences for one paired element."""
    out: list[dict] = []
    if old.get("kind") != new.get("kind"):
        out.append({"field": "kind", "from": old.get("kind"), "to": new.get("kind")})
    if old.get("name") != new.get("name"):
        out.append({"field": "name", "from": old.get("name"), "to": new.get("name")})
    if old.get("text_hash") != new.get("text_hash") or old.get("text") != new.get("text"):
        out.append({"field": "text",
                    "from": _short(old.get("text") or ""), "to": _short(new.get("text") or ""),
                    "from_full": old.get("text") or "", "to_full": new.get("text") or "",
                    "from_hash": old.get("text_hash"), "to_hash": new.get("text_hash")})
    so, sn = old.get("style") or {}, new.get("style") or {}
    keys = sorted(set(so) | set(sn))
    diff_keys = [k for k in keys if so.get(k) != sn.get(k)]
    if diff_keys:
        out.append({"field": "style", "keys": diff_keys,
                    "from": {k: so.get(k) for k in diff_keys},
                    "to": {k: sn.get(k) for k in diff_keys},
                    "from_hash": old.get("style_hash"), "to_hash": new.get("style_hash")})
    return out


def _element_ref(el: dict, page: int, side: str, **extra) -> dict:
    ref = {"page": page, "side": side, "shape_id": el.get("shape_id"),
           "name": el.get("name"), "kind": el.get("kind"), "bbox": el.get("bbox"),
           "text": _short(el.get("text") or ""), "text_hash": el.get("text_hash"),
           "style_hash": el.get("style_hash"),
           "is_placeholder": bool(el.get("is_placeholder")), "is_title": bool(el.get("is_title"))}
    for key, value in extra.items():
        ref[key] = value
    return ref


def diff_snapshots(old: dict, new: dict, *,
                   page_threshold: float = PAGE_THRESHOLD,
                   move_tol: float = MOVE_TOL_PT,
                   max_pair_pt: float | None = None) -> dict:
    pages_old, pages_new = old["slides"], new["slides"]
    canvas = new.get("canvas_pt") or old.get("canvas_pt") or [960.0, 540.0]
    if max_pair_pt is None:
        max_pair_pt = round(0.25 * math.hypot(float(canvas[0]), float(canvas[1])), 2)

    pairs, slides_added, slides_removed = pair_pages(pages_old, pages_new, page_threshold)

    pair_totals = {"by_id": 0, "by_name": 0, "by_position": 0}
    report: dict = {
        "schema": SCHEMA,
        "old": {"path": (old.get("deck") or {}).get("path"), "sha256": (old.get("deck") or {}).get("sha256"),
                "slide_count": len(pages_old),
                "element_count": sum(len(elements_of(p)) for p in pages_old)},
        "new": {"path": (new.get("deck") or {}).get("path"), "sha256": (new.get("deck") or {}).get("sha256"),
                "slide_count": len(pages_new),
                "element_count": sum(len(elements_of(p)) for p in pages_new)},
        "pairing": {"page_threshold": page_threshold, "move_tol_pt": move_tol,
                    "max_pair_pt": max_pair_pt, "canvas_pt": canvas,
                    "pages": [dict(p) for p in pairs],
                    "slides_added": slides_added, "slides_removed": slides_removed},
        "added": [], "removed": [], "moved": [], "changed": [],
        "pages": [], "summary": {},
    }

    for pair in pairs:
        i, j = pair["old"], pair["new"]
        old_page, new_page = pages_old[i - 1], pages_new[j - 1]
        els_old, els_new = elements_of(old_page), elements_of(new_page)
        element_pairs, added, removed = pair_elements(els_old, els_new, max_pair_pt)
        for p in element_pairs:
            pair_totals[p["method"]] = pair_totals.get(p["method"], 0) + 1
        summary = {"page": j, "from_page": i, "pair_method": pair["method"],
                   "score": pair["score"], "added": len(added), "removed": len(removed),
                   "moved": 0, "changed": 0, "changed_elements": 0}
        touched: set[int] = set()          # pair indices that produced a move or a change

        for el in added:
            report["added"].append(_element_ref(el, j, "new", from_page=i, pair_method=None))
        for el in removed:
            report["removed"].append(_element_ref(el, i, "old", page_new=j, pair_method=None))

        for p_idx, p in enumerate(element_pairs):
            o, n, method = p["old"], p["new"], p["method"]
            ref = {"page": j, "from_page": i, "pair_method": method,
                   "pair_distance": p.get("distance"),
                   "shape_id": n.get("shape_id"), "old_shape_id": o.get("shape_id"),
                   "name": n.get("name"), "old_name": o.get("name"), "kind": n.get("kind"),
                   "is_placeholder": bool(n.get("is_placeholder")),
                   "is_title": bool(n.get("is_title"))}
            geo = geometry_delta(o, n, move_tol)
            if geo:
                report["moved"].append({**ref, **geo})
                touched.add(p_idx)
            changes = content_changes(o, n)
            if changes:
                report["changed"].append({**ref, "fields": [c["field"] for c in changes],
                                          "changes": changes})
                touched.add(p_idx)

        summary["moved"] = sum(1 for m in report["moved"] if m["page"] == j)
        summary["changed"] = sum(1 for c in report["changed"] if c["page"] == j)
        summary["changed_elements"] = len(touched)
        summary["unchanged"] = not (summary["added"] or summary["removed"]
                                    or summary["moved"] or summary["changed"])
        report["pages"].append(summary)

    for j in slides_added:
        report["pages"].append({"page": j, "from_page": None, "pair_method": None,
                                "score": None, "added": len(elements_of(pages_new[j - 1])),
                                "removed": 0, "moved": 0, "changed": 0,
                                "changed_elements": len(elements_of(pages_new[j - 1])),
                                "unchanged": False, "page_added": True})
        for el in elements_of(pages_new[j - 1]):
            report["added"].append(_element_ref(el, j, "new", pair_method=None))

    for i in slides_removed:
        report["pages"].append({"page": i, "from_page": None, "pair_method": None,
                                "score": None, "added": 0,
                                "removed": len(elements_of(pages_old[i - 1])), "moved": 0,
                                "changed": 0,
                                "changed_elements": len(elements_of(pages_old[i - 1])),
                                "unchanged": False, "page_removed": True})
        for el in elements_of(pages_old[i - 1]):
            report["removed"].append(_element_ref(el, i, "old", pair_method=None))

    report["pages"].sort(key=lambda p: (p["page"], p.get("from_page") or 0))
    changed_pages = [p["page"] for p in report["pages"] if not p["unchanged"]]
    report["summary"] = {
        "slides_before": len(pages_old), "slides_after": len(pages_new),
        "slides_added": len(slides_added), "slides_removed": len(slides_removed),
        "pages_changed": len(changed_pages), "changed_pages": changed_pages,
        "elements_added": len(report["added"]), "elements_removed": len(report["removed"]),
        "elements_moved": len(report["moved"]), "elements_changed": len(report["changed"]),
        "pairing": pair_totals,
        "identical": not (report["added"] or report["removed"] or report["moved"]
                          or report["changed"] or slides_added or slides_removed),
    }
    return report


# --------------------------------------------------------------------------- #
# rendering
# --------------------------------------------------------------------------- #
def _label(page: dict) -> str:
    """A short human handle for a page: the longest line that reads like language."""
    texts = []
    for el in elements_of(page):
        text = (el.get("text") or "").replace("\n", " ").strip()
        if not text:
            continue
        if sum(1 for ch in text if "\u4e00" <= ch <= "\u9fff") >= 2 or len(text) >= 6:
            texts.append(text)
    if not texts:
        return f"<{len(elements_of(page))} shapes>"
    best = max(texts, key=lambda t: (sum(1 for ch in t if "\u4e00" <= ch <= "\u9fff"), len(t)))
    return best[:24]


def _bbox(box) -> str:
    if not box:
        return "（继承版式，无坐标）"
    return "[" + ", ".join(f"{v:g}" for v in box) + "]"


def status_lines(report: dict, old: dict, new: dict) -> list[str]:
    """git-status style: M modified, R moved page, A added, D deleted."""
    by_page = {p["page"]: p for p in report["pages"]}
    rows: list[tuple[str, str]] = []
    for j, page in enumerate(new["slides"], 1):
        info = by_page.get(j, {})
        if not info:
            continue
        if info.get("page_added"):
            rows.append(("A", f"现第 {j} 页  「{_label(page)}」  整页新增"))
        elif info.get("unchanged"):
            rows.append((" ", f"现第 {j} 页  「{_label(page)}」  未变"))
        else:
            bits = []
            if info.get("from_page") and info["from_page"] != j:
                bits.append(f"原第 {info['from_page']} 页")
            for key, name in (("added", "新增"), ("removed", "删除"),
                              ("moved", "移动"), ("changed", "改动")):
                if info.get(key):
                    bits.append(f"{name} {info[key]}")
            rows.append(("M", f"现第 {j} 页  「{_label(page)}」  " + "，".join(bits)))
    for i in report["pairing"]["slides_removed"]:
        rows.append(("D", f"原第 {i} 页  「{_label(old['slides'][i - 1])}」  整页删除"))
    if not any(code.strip() for code, _ in rows):
        return ["（无变化）"]
    return [f"{code:>2}  {text}" for code, text in rows]


def to_markdown(report: dict, old: dict, new: dict, old_path: str, new_path: str) -> str:
    s = report["summary"]
    pairing = report["pairing"]
    out = ["# deck 快照差异\n",
           f"- 基线：`{old_path}`（sha256 {str(report['old']['sha256'])[:12]}…，"
           f"{s['slides_before']} 页 / {report['old']['element_count']} 元素）",
           f"- 对照：`{new_path}`（sha256 {str(report['new']['sha256'])[:12]}…，"
           f"{s['slides_after']} 页 / {report['new']['element_count']} 元素）",
           f"- 页配对：阈值 {pairing['page_threshold']}，最近中心距上限 "
           f"{pairing['max_pair_pt']:g} pt，位移容差 {pairing['move_tol_pt']:g} pt",
           f"- 结果：新增 {s['elements_added']} / 删除 {s['elements_removed']} / "
           f"移动 {s['elements_moved']} / 改动 {s['elements_changed']}，"
           f"涉及 {s['pages_changed']} 页"
           + ("；整页新增 " + str(s["slides_added"]) + " / 删除 " + str(s["slides_removed"])
              if s["slides_added"] or s["slides_removed"] else ""),
           ""]
    out.append("```")
    out.extend(status_lines(report, old, new))
    out.append("```")
    out.append("")

    out.append("## 页级摘要\n")
    out.append("| 现页 | 原页 | 配对方式 | 相似度 | 新增 | 删除 | 移动 | 改动 |")
    out.append("|---|---|---|---|---|---|---|---|")
    for page in report["pages"]:
        origin = page.get("from_page")
        origin = "—" if origin is None else (f"{origin}" + ("（移页）" if origin != page["page"] else ""))
        score = "—" if page.get("score") is None else f"{page['score']:.2f}"
        out.append(f"| {page['page']} | {origin} | {page.get('pair_method') or '—'} | {score} | "
                   f"{page['added']} | {page['removed']} | {page['moved']} | {page['changed']} |")
    out.append("")

    if report["changed"]:
        out.append("## 改动（文字 / 样式 / 类型 / 名字）\n")
        for c in report["changed"]:
            head = (f"- **现第 {c['page']} 页** · `{c['name']}`（{c['kind']}，"
                    f"{c['pair_method']}）")
            out.append(head)
            for ch in c["changes"]:
                if ch["field"] == "text":
                    out.append(f"  - 文字：{ch['from']!r} → {ch['to']!r}")
                elif ch["field"] == "style":
                    for key in ch["keys"]:
                        out.append(f"  - 样式 `{key}`：{ch['from'][key]!r} → {ch['to'][key]!r}")
                else:
                    out.append(f"  - {ch['field']}：{ch['from']!r} → {ch['to']!r}")
        out.append("")

    if report["moved"]:
        out.append("## 移动（含缩放）\n")
        for m in report["moved"]:
            out.append(f"- **现第 {m['page']} 页** · `{m['name']}`（{m['kind']}，{m['pair_method']}）："
                       f"位移 ({m['dx_pt']:+.1f}, {m['dy_pt']:+.1f}) pt，"
                       f"尺寸 ({m['dw_pt']:+.1f}, {m['dh_pt']:+.1f}) pt；"
                       f"{_bbox(m['from_bbox'])} → {_bbox(m['to_bbox'])}")
        out.append("")

    if report["added"]:
        out.append("## 新增\n")
        for a in report["added"]:
            where = f"现第 {a['page']} 页"
            out.append(f"- **{where}** · `{a['name']}`（{a['kind']}，id {a['shape_id']}）："
                       f"{a['text'][:60]!r}，{_bbox(a['bbox'])}")
        out.append("")

    if report["removed"]:
        out.append("## 删除\n")
        for r in report["removed"]:
            where = f"原第 {r['page']} 页"
            if r.get("page_new"):
                where += f"（现第 {r['page_new']} 页）"
            out.append(f"- **{where}** · `{r['name']}`（{r['kind']}，id {r['shape_id']}）："
                       f"{r['text'][:60]!r}")
        out.append("")

    if report["pairing"]["slides_added"]:
        out.append(f"**整页新增**（现第）：{report['pairing']['slides_added']}\n")
    if report["pairing"]["slides_removed"]:
        out.append(f"**整页删除**（原第）：{report['pairing']['slides_removed']}\n")

    out.append("## 接下来怎么做\n")
    out.append("1. **先落盘**：把本文件贴进 `work/<p>/iterations.md` —— 这是唯一能证明"
               "「用户的改动没被丢」的痕迹。")
    out.append("2. **映射回计划**：`python scripts/diff_to_plan.py --diff <diff.json> "
               "--plan work/<p>/plan.json`，它标出哪些逻辑页与 `claim` 过期。")
    out.append("3. **只改受影响页**：按清单用 `page_session.py` / `ppt_driver.py` 增量修改"
               "同一个 `deck.pptx`，**不要整体重新生成**。")
    return "\n".join(out) + "\n"


def main(argv: list[str] | None = None) -> int:
    _force_utf8_stdout()
    ap = argparse.ArgumentParser(description="Diff two deck snapshots (no PowerPoint).")
    ap.add_argument("--old", required=True, help="baseline snapshot (snapshot_deck.py)")
    ap.add_argument("--new", required=True, help="snapshot to compare against the baseline")
    ap.add_argument("--md", help="write the human-readable report here")
    ap.add_argument("--json", help="write the machine-readable report here")
    ap.add_argument("--move-tol-pt", type=float, default=MOVE_TOL_PT,
                    help="geometry delta that counts as moved/resized (default 0.5pt)")
    ap.add_argument("--page-threshold", type=float, default=PAGE_THRESHOLD,
                    help="page similarity needed to pair two pages (default 0.5)")
    ap.add_argument("--max-pair-pt", type=float, default=None,
                    help="max centre distance for by_position pairing "
                         "(default: 25%% of the canvas diagonal)")
    ap.add_argument("--quiet", action="store_true", help="only print the summary line")
    args = ap.parse_args(argv)

    try:
        old = load_snapshot(Path(args.old))
        new = load_snapshot(Path(args.new))
    except InputError as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 2

    report = diff_snapshots(old, new, page_threshold=args.page_threshold,
                            move_tol=args.move_tol_pt, max_pair_pt=args.max_pair_pt)

    if args.json:
        out = Path(args.json)
        out.parent.mkdir(parents=True, exist_ok=True)
        out.write_text(json.dumps(report, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    if args.md:
        out = Path(args.md)
        out.parent.mkdir(parents=True, exist_ok=True)
        out.write_text(to_markdown(report, old, new, args.old, args.new), encoding="utf-8")

    s = report["summary"]
    if not args.quiet:
        print("```")
        for line in status_lines(report, old, new):
            print(line)
        print("```")
    print(f"{Path(args.old).name} → {Path(args.new).name}: "
          f"新增 {s['elements_added']} / 删除 {s['elements_removed']} / "
          f"移动 {s['elements_moved']} / 改动 {s['elements_changed']}；"
          f"{s['pages_changed']} 页受影响"
          + ("（无差异）" if s["identical"] else ""))
    if args.json:
        print(f"json: {args.json}")
    if args.md:
        print(f"md:   {args.md}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
