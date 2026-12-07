#!/usr/bin/env python
"""Map a deck diff back onto ``plan.json``: which logical pages are now stale?

Why this exists
---------------
``diff_deck.py`` answers "what did the human change in the deck?". The S6.5
loop needs one more step: the deck and ``plan.json`` must stay in agreement
(``references/18-native-roundtrip.md`` §4.5), so the diff has to be translated
into *plan* terms -- logical page, element, and the ``claim`` that may no
longer be true.

This tool only **advises**. It never writes ``plan.json``: editing a plan is an
authoring decision (the claim is a story decision, the bbox is a layout one),
and a tool that silently rewrote it would destroy the "plan is reviewed" rule.

How a physical page is mapped
-----------------------------
Physical slides are numbered 1..N by walking ``logical_pages`` in order and
counting their ``physical_slides`` -- the same convention
``verify_deck.py --plan`` uses. A diff entry that belongs to the new deck is
matched by that number; an element is matched to a plan element by its ``name``
(a shape that is not in the plan is reported as such, never guessed at).

When a ``claim`` is flagged as possibly stale
---------------------------------------------
* the claim's own element changed text;
* a title element changed (the headline usually restates the claim);
* three or more elements changed on the page (the claim's support moved);
* an element the claim quotes was deleted.
Every flag prints the rule that fired, so a wrong guess is visible instead of
silent.

Units
-----
``plan.json`` bbox is in the canvas unit. Hand-written plans use **inches**
(``deck.canvas_in``); deck snapshots and ``page_session.py`` use **points**.
``--plan-bbox-unit`` (default ``auto``) picks by comparing the plan numbers with
``deck.canvas_in`` and says so in the report.

Usage
-----
    python diff_to_plan.py --diff work/p08/diff.json --plan work/p08/plan.json
    python diff_to_plan.py --diff d.json --plan p.json --md to-plan.md --json to-plan.json

Exit codes: 0 mapped (possibly with stale claims to fix), 1 the plan cannot be
mapped at all, 2 an input is missing or unreadable.
"""
from __future__ import annotations

import argparse
import hashlib
import json
import sys
from pathlib import Path

SCHEMA = "acadeck.diff-to-plan/1"
GEO_TOL_PT = 0.5


class InputError(Exception):
    """An input could not be read."""


def _force_utf8_stdout() -> None:
    for stream in (sys.stdout, sys.stderr):
        enc = (getattr(stream, "encoding", "") or "").lower().replace("-", "")
        if enc != "utf8":
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")  # type: ignore[union-attr]
            except (AttributeError, ValueError):
                pass


def _load(path: Path, what: str) -> dict:
    if not path.is_file():
        raise InputError(f"no such {what}: {path}")
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError) as exc:
        raise InputError(f"cannot read {path}: {exc}") from exc
    if not isinstance(data, dict):
        raise InputError(f"{path} is not a JSON object")
    return data


def sha256_file(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def flatten_plan(plan: dict) -> list[dict]:
    """Physical slides in order, each carrying its logical page."""
    out: list[dict] = []
    for page in plan.get("logical_pages") or []:
        for k, slide in enumerate(page.get("physical_slides") or []):
            out.append({"index": len(out) + 1, "logical": page, "slide": slide,
                        "is_first": k == 0})
    return out


def plan_element(slide: dict, name) -> dict | None:
    for el in slide.get("elements") or []:
        if el.get("name") == name:
            return el
    return None


def bbox_unit(plan: dict, flat: list[dict], override: str) -> tuple[str, str]:
    """``(unit, why)`` for the plan's bbox numbers."""
    if override in ("in", "pt"):
        return override, f"--plan-bbox-unit {override}"
    canvas_in = (plan.get("deck") or {}).get("canvas_in")
    boxes = [el.get("bbox") for s in flat for el in (s["slide"].get("elements") or [])
             if isinstance(el.get("bbox"), list) and len(el["bbox"]) == 4]
    if not canvas_in or not boxes:
        return "pt", "no deck.canvas_in to check against; treating plan bbox as points"
    widest = max(max(abs(v) for v in box) for box in boxes)
    if widest <= float(canvas_in[0]) * 1.2:
        return "in", f"plan bbox fits inside canvas_in {canvas_in} → inches"
    return "pt", f"plan bbox ({widest:g}) exceeds canvas_in {canvas_in} → points"


def to_pt(box, unit: str):
    if not isinstance(box, list) or len(box) != 4:
        return None
    factor = 72.0 if unit == "in" else 1.0
    return [round(float(v) * factor, 2) for v in box]


def diff_entries_by_page(diff: dict) -> dict[int, list[tuple[str, dict]]]:
    """``{new-side page: [(category, entry), ...]}``."""
    out: dict[int, list[tuple[str, dict]]] = {}
    for category in ("added", "removed", "moved", "changed"):
        for entry in diff.get(category) or []:
            page = entry.get("page_new") if category == "removed" else entry.get("page")
            page = page if isinstance(page, int) else entry.get("page")
            if isinstance(page, int):
                out.setdefault(page, []).append((category, entry))
    return out


def analyse_page(flat_slide: dict, entries: list[tuple[str, dict]],
                 unit: str) -> dict:
    logical = flat_slide["logical"]
    slide = flat_slide["slide"]
    page_no = flat_slide["index"]
    claim = (logical.get("claim") or "").strip()
    actions: list[dict] = []
    claim_reasons: list[str] = []
    content_changes = 0

    for category, entry in entries:
        name = entry.get("name")
        el = plan_element(slide, name)
        plan_el_id = (el or {}).get("id")
        plan_text = (el or {}).get("text")
        plan_text_s = plan_text if isinstance(plan_text, str) else ""
        plan_box = to_pt((el or {}).get("bbox"), unit)

        if category == "added":
            actions.append({
                "kind": "element-added", "element": plan_el_id, "name": name,
                "reason": "deck 里有、plan 里没有这个元素",
                "deck": {"kind": entry.get("kind"), "bbox": entry.get("bbox"),
                         "text": entry.get("text")},
                "suggest": f"在 {logical.get('id')} 的 physical_slides 里补一个 "
                           f"{{id, kind: {entry.get('kind')!r}, name: {name!r}, "
                           f"bbox: {entry.get('bbox')}}}"})
            content_changes += 1
            continue

        if category == "removed":
            actions.append({
                "kind": "element-removed", "element": plan_el_id, "name": name,
                "reason": "plan 里有、deck 里已被删除",
                "plan": {"kind": (el or {}).get("kind"), "bbox": plan_box,
                         "text": plan_text_s},
                "suggest": f"从 {logical.get('id')} 的 elements 里删掉 name={name!r}"})
            content_changes += 1
            if plan_text_s and claim and plan_text_s[:16] in claim:
                claim_reasons.append(
                    f"claim 引用的元素 `{name}` 被删除（claim 里出现其文字）")
            continue

        # moved / changed share the pairing metadata
        if el is None:
            actions.append({
                "kind": "element-unknown", "element": None, "name": name,
                "reason": "deck 里改动的这个形状在 plan 里找不到同名元素",
                "deck": {"shape_id": entry.get("shape_id"), "kind": entry.get("kind")},
                "suggest": f"确认 {logical.get('id')} 是否真的应该有这个形状；"
                           f"是的话补进 elements，不是的话说明 deck 多了东西"})
            content_changes += 1
            continue

        for change in entry.get("changes") or []:
            field = change.get("field")
            if field == "text":
                actions.append({
                    "kind": "text", "element": plan_el_id, "name": name,
                    "reason": "文字与 plan 不一致",
                    "plan": plan_text_s, "deck": change.get("to_full"),
                    "suggest": f"把 {logical.get('id')} 元素 {plan_el_id!r} 的 text 改成"
                               f" {change.get('to_full')!r}"})
                content_changes += 1
                if plan_text_s and claim and (plan_text_s == claim
                                              or plan_text_s[:16] in claim):
                    claim_reasons.append(f"claim 来源元素 `{name}` 的文字已改")
            elif field == "style":
                actions.append({
                    "kind": "style", "element": plan_el_id, "name": name,
                    "reason": "样式变了（字号/粗体/颜色/填充/线宽）",
                    "plan": change.get("from"), "deck": change.get("to"),
                    "keys": change.get("keys"),
                    "suggest": "plan 不记录样式：确认这是你要的效果；"
                               "若是设计规格变了，改 design_spec / references，别改 plan"})
                content_changes += 1
            elif field in ("kind", "name"):
                actions.append({
                    "kind": field, "element": plan_el_id, "name": name,
                    "reason": f"{field} 变了",
                    "plan": change.get("from"), "deck": change.get("to"),
                    "suggest": f"同步 {logical.get('id')} 元素 {plan_el_id!r} 的 "
                               f"{field}（名字承载 Morph 连续性，别忽略）"})
                content_changes += 1

        if category == "moved":
            to_box = entry.get("to_bbox")
            stale = plan_box is None or max(abs(a - b) for a, b in zip(plan_box, to_box)) >= GEO_TOL_PT
            if not stale:
                continue          # deck moved, but the plan already says where it is
            actions.append({
                "kind": "bbox", "element": plan_el_id, "name": name,
                "reason": "位置/尺寸与 plan 不一致",
                "plan": plan_box, "deck": to_box,
                "delta_pt": {"dx": entry.get("dx_pt"), "dy": entry.get("dy_pt"),
                             "dw": entry.get("dw_pt"), "dh": entry.get("dh_pt")},
                "suggest": f"把 {logical.get('id')} 元素 {plan_el_id!r} 的 bbox 改成 "
                           f"{to_box}（pt）"})
            content_changes += 1

        if category == "changed" and entry.get("is_title"):
            reason = f"标题元素 `{name}` 被改动，claim 需要复核"
            if reason not in claim_reasons:
                claim_reasons.append(reason)

    if content_changes >= 3 and not claim_reasons:
        claim_reasons.append(f"该页 {content_changes} 处元素改动，claim 的支撑可能不再成立")

    return {
        "id": logical.get("id"), "page_number": logical.get("page_number"),
        "title": logical.get("title"), "claim": claim,
        "physical_page": page_no,
        "claim_at_risk": bool(claim_reasons) if claim else False,
        "claim_reasons": claim_reasons,
        "actions": actions,
    }


def analyse(diff: dict, plan: dict, unit_override: str = "auto") -> dict:
    flat = flatten_plan(plan)
    unit, why = bbox_unit(plan, flat, unit_override)
    by_page = diff_entries_by_page(diff)

    pages: list[dict] = []
    seen: set[str] = set()
    unmapped: list[int] = []
    for flat_slide in flat:
        entries = by_page.get(flat_slide["index"]) or []
        if not entries:
            continue
        logical_id = str(flat_slide["logical"].get("id"))
        if logical_id in seen:
            # a logical page spans several physical slides; merge the actions
            target = next(p for p in pages if p["id"] == logical_id)
            merged = analyse_page(flat_slide, entries, unit)
            target["actions"].extend(merged["actions"])
            target["claim_reasons"].extend(merged["claim_reasons"])
            target["claim_at_risk"] = target["claim_at_risk"] or merged["claim_at_risk"]
            target["physical_page"] = f'{target["physical_page"]},{flat_slide["index"]}'
            continue
        seen.add(logical_id)
        pages.append(analyse_page(flat_slide, entries, unit))

    covered = {int(str(p["physical_page"]).split(",")[0]) for p in pages}
    for page in sorted(by_page):
        if page > len(flat):
            unmapped.append(page)

    structure = {
        "slides_added": (diff.get("pairing") or {}).get("slides_added") or [],
        "slides_removed": (diff.get("pairing") or {}).get("slides_removed") or [],
    }
    summary = {
        "pages_to_update": [p["id"] for p in pages],
        "pages_with_stale_claim": [p["id"] for p in pages if p["claim_at_risk"]],
        "actions": sum(len(p["actions"]) for p in pages),
        "unmapped_pages": unmapped,
        "plan_unit": unit,
        "structure_changed": bool(structure["slides_added"] or structure["slides_removed"]),
    }
    return {"schema": SCHEMA, "unit": {"bbox": unit, "why": why},
            "pages": pages, "structure": structure, "summary": summary,
            "diff_summary": diff.get("summary") or {},
            "plan_logical_pages": len(plan.get("logical_pages") or []),
            "plan_physical_slides": len(flat),
            "covered_pages": sorted(covered)}


def to_markdown(result: dict, plan_path: str, plan_sha: str, diff_path: str) -> str:
    s = result["summary"]
    out = ["# diff → plan 映射\n",
           f"- diff：`{diff_path}`（新增 {result['diff_summary'].get('elements_added', '—')} / "
           f"删除 {result['diff_summary'].get('elements_removed', '—')} / "
           f"移动 {result['diff_summary'].get('elements_moved', '—')} / "
           f"改动 {result['diff_summary'].get('elements_changed', '—')}）",
           f"- plan：`{plan_path}`（{result['plan_logical_pages']} 个逻辑页 / "
           f"{result['plan_physical_slides']} 张物理页，sha256 {plan_sha[:12]}…）",
           f"- plan bbox 单位：**{result['unit']['bbox']}**（{result['unit']['why']}）",
           f"- 需要更新的逻辑页：{('、'.join(s['pages_to_update']) or '（无）')}",
           f"- claim 可能过期：{('、'.join(s['pages_with_stale_claim']) or '（无）')}",
           ""]
    if s["unmapped_pages"]:
        out.append(f"> ⚠️ diff 里的物理页 {s['unmapped_pages']} 超出 plan 的范围："
                   f"plan 落后于成品，先跑 `plan_from_deck.py` 把页数对齐，"
                   f"否则所有按页比对都会错位。\n")
    if s["structure_changed"]:
        out.append(f"> ⚠️ 整页增删：新增 {result['structure']['slides_added']} / "
                   f"删除 {result['structure']['slides_removed']}——这是结构变化，"
                   f"改完 plan 要回 S4 复核页序，再回 S6。\n")
    if not result["pages"]:
        out.append("（没有需要映射的改动）\n")
    for page in result["pages"]:
        flag = " ⚠️ claim 可能过期" if page["claim_at_risk"] else ""
        out.append(f"## {page['id']}（物理第 {page['physical_page']} 页）"
                   f"「{page.get('title') or ''}」 → 需要更新{flag}\n")
        if page["claim"]:
            out.append(f"- claim：`{page['claim']}`")
        for reason in page["claim_reasons"]:
            out.append(f"  - ⚠️ {reason}")
        out.append("")
        for action in page["actions"]:
            out.append(f"- **{action['kind']}** · `{action['name']}`"
                       f"（plan 元素 `{action.get('element')}`）：{action['reason']}")
            if action.get("plan") not in (None, ""):
                out.append(f"  - plan：{action['plan']!r}")
            if action.get("deck") not in (None, ""):
                out.append(f"  - deck：{action['deck']!r}")
            out.append(f"  - 建议：{action['suggest']}")
        out.append("")
    out.append("## 不要自动改\n")
    out.append("本工具只输出建议，**没有也不会修改 `plan.json`**"
               f"（sha256 {plan_sha[:12]}… 可自行核对）。")
    out.append("改完 plan 跑 `python scripts/verify_plan.py work/<p>/plan.json`，"
               "再按本清单只改那几页——**不要整体重新生成 deck**。")
    return "\n".join(out) + "\n"


def main(argv: list[str] | None = None) -> int:
    _force_utf8_stdout()
    ap = argparse.ArgumentParser(
        description="Map a deck diff onto plan.json (advice only; never writes it).")
    ap.add_argument("--diff", required=True, help="diff_deck.py --json output")
    ap.add_argument("--plan", required=True, help="plan.json to map onto")
    ap.add_argument("--plan-bbox-unit", choices=["auto", "in", "pt"], default="auto",
                    help="unit of plan bbox numbers (default: detect, usually pt)")
    ap.add_argument("--md", help="write the advice report here")
    ap.add_argument("--json", help="write the machine-readable mapping here")
    ap.add_argument("--quiet", action="store_true", help="only print the summary line")
    args = ap.parse_args(argv)

    try:
        diff = _load(Path(args.diff), "diff")
        plan = _load(Path(args.plan), "plan")
    except InputError as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 2

    flat = flatten_plan(plan)
    if not flat:
        print("ERROR: plan has no logical_pages[].physical_slides to map onto; "
              "rebuild it with plan_from_deck.py or write the plan first",
              file=sys.stderr)
        return 1

    result = analyse(diff, plan, args.plan_bbox_unit)
    plan_sha = sha256_file(Path(args.plan))

    if args.json:
        out = Path(args.json)
        out.parent.mkdir(parents=True, exist_ok=True)
        out.write_text(json.dumps({**result, "plan_file": {"path": args.plan,
                                                           "sha256": plan_sha,
                                                           "written": False}},
                                  ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    if args.md:
        out = Path(args.md)
        out.parent.mkdir(parents=True, exist_ok=True)
        out.write_text(to_markdown(result, args.plan, plan_sha, args.diff), encoding="utf-8")

    s = result["summary"]
    if not args.quiet:
        for page in result["pages"]:
            flag = "  ⚠️ claim 可能过期" if page["claim_at_risk"] else ""
            print(f"  {page['id']}（物理第 {page['physical_page']} 页）: "
                  f"{len(page['actions'])} 项待改{flag}")
        if s["unmapped_pages"]:
            print(f"  ⚠️ 超出 plan 范围的物理页：{s['unmapped_pages']}"
                  f"（plan 落后，先 plan_from_deck.py 对齐）")
    print(f"diff → plan: {s['actions']} 项待改，涉及 "
          f"{len(s['pages_to_update'])} 个逻辑页"
          f"（claim 可能过期 {len(s['pages_with_stale_claim'])} 个）；"
          f"plan 未被修改")
    if args.json:
        print(f"json: {args.json}")
    if args.md:
        print(f"md:   {args.md}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
