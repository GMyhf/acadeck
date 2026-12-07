"""Portable revision plans, conflict detection and read-only capture of native branches."""
from __future__ import annotations

import json
import math
import os
import re
from pathlib import Path
from zipfile import ZipFile

from revision_snapshot import FIELDS, GROUP, KEY, ROLE, ROLES, Slide, digest, lookup_shape, scan, styles_preserved

SCHEMA = "acadeck.patch/1"
TOKEN = re.compile(r"^[a-zA-Z0-9][a-zA-Z0-9_.-]*$")
PICTURES = {".png", ".jpg", ".jpeg", ".bmp", ".gif", ".tif", ".tiff"}


def load(path: Path) -> dict:
    data = json.loads(path.read_text(encoding="utf-8-sig"))
    if data.get("schema", SCHEMA) != SCHEMA:
        raise ValueError(f"未知修改单版本：{path}")
    if set(data) - {"schema", "changes", "insertions"}:
        raise ValueError(f"修改单包含未知字段：{path}")
    for change in data.get("changes", []):
        if change["field"] == "picture":
            change["after"]["file"] = str((path.parent / change["after"]["file"]).resolve())
    for new in data.get("insertions", []):
        if "source" in new:
            new["source"] = str((path.parent / new["source"]).resolve())
    return data


def write(path: Path, data: dict) -> None:
    clone = json.loads(json.dumps(data, ensure_ascii=False))
    for change in clone.get("changes", []):
        if change["field"] == "picture":
            change["after"]["file"] = relpath(change["after"]["file"], path.parent)
    for new in clone.get("insertions", []):
        if "source" in new:
            new["source"] = relpath(new["source"], path.parent)
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(clone, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


def relpath(path: str, folder: Path) -> str:
    try:
        return os.path.relpath(path, folder)
    except ValueError:  # Windows paths on different volumes
        return path


def same(field: str, a, b) -> bool:
    if field == "picture":
        return (a if isinstance(a, str) else a["sha256"]) == (b if isinstance(b, str) else b["sha256"])
    if field in FIELDS:
        return isinstance(a, (int, float)) and isinstance(b, (int, float)) and abs(a - b) <= .025
    return a == b


def plan_value(slide: Slide, change: dict):
    field = change["field"]
    if field == "notes":
        return slide.notes
    if field in ("group", "role"):
        return slide.tags.get(GROUP if field == "group" else ROLE, "")
    sh = lookup_shape(slide, change["shape"])
    if sh.is_footer:
        raise ValueError(f"{sh.name!r} 是同步页码对象，请修改页面分组后执行 sync")
    if field in FIELDS:
        if sh.bbox is None:
            raise ValueError("该对象没有独立可定位的边界框")
        return sh.bbox[FIELDS.index(field)]
    if field == "text":
        if sh.text is None or sh.formulas:
            raise ValueError("此操作只处理普通原生文本；原生公式保留在 PowerPoint 内编辑")
        return sh.text
    if field == "picture":
        if not sh.can_replace_picture:
            raise ValueError("原地换图只支持普通内嵌位图。裁剪、图片特效、链接或动画请在 PowerPoint 修改")
        return sh.picture
    raise ValueError(f"未知字段 {field!r}")


def locate_for_change(slide: Slide, row: dict):
    try:
        return lookup_shape(slide, row["shape"])
    except ValueError:
        # PowerPoint assigns a new object id when it re-embeds a bitmap. A retry
        # can use the old name only if it already holds the exact requested file.
        if row["field"] != "picture" or not row.get("shape_name"):
            raise
        sh = lookup_shape(slide, row["shape_name"])
        if row["after"].get("sha256") != sh.picture:
            raise
        return sh


def normalize_change(slide: Slide, row: dict) -> dict:
    if "before" not in row or "after" not in row:
        raise ValueError("每条修改需要 before 与 after")
    field = row["field"]
    after = row["after"]
    sh = None if field in ("notes", "group", "role") else locate_for_change(slide, row)
    current = plan_value(slide, row if sh is None else {**row, "shape": sh.id})
    if field == "picture":
        p = Path(after["file"])
        if p.suffix.lower() not in PICTURES or not p.is_file():
            raise ValueError(f"换图文件不存在或格式不支持：{p}")
        d = digest(p.read_bytes())
        if after.get("sha256", d) != d:
            raise ValueError(f"换图文件内容已变：{p}")
        after = {"file": str(p), "sha256": d}
    elif field in FIELDS:
        if isinstance(after, bool) or not isinstance(after, (int, float)) or not math.isfinite(after):
            raise ValueError(f"{field} 需要有限数值")
        if field in ("width", "height") and after <= 0:
            raise ValueError(f"{field} 需要大于 0")
    elif not isinstance(after, str):
        raise ValueError(f"{field} 需要文本")
    elif field in ("notes", "text"):
        after = after.replace("\r\n", "\n").replace("\r", "\n")
    elif field == "role":
        after = after.upper()
        if after not in ROLES:
            raise ValueError(f"未知页面角色 {after!r}")
    elif field == "group":
        after = after.upper()
        if not TOKEN.fullmatch(after):
            raise ValueError("逻辑页组需为字母、数字、下划线、点或连字符")
    if not same(field, current, row["before"]) and not same(field, current, after):
        detail = sh.name if sh else "幻灯片"
        raise ValueError(f"第 {slide.index} 张（ID {slide.id}）{detail} / {field} 已变"
                         f"\n基准 {row['before']!r}\n当前 {current!r}\n请求 {after!r}")
    clean = {"slide": slide.id, "field": field, "before": row["before"], "after": after}
    if sh:
        clean["shape"] = sh.id
        clean["shape_name"] = sh.name
    return clean


def merge(slides: list[Slide], plans: list[tuple[str, dict]]) -> dict:
    by_slide = {s.id: s for s in slides}
    previous = {s.tags[KEY]: s for s in slides if KEY in s.tags}
    changes = {}
    insertions = {}
    faults = []
    for label, plan in plans:
        for row in plan.get("changes", []):
            try:
                slide = by_slide[row["slide"]]
                change = normalize_change(slide, row)
                key = change["slide"], change.get("shape"), change["field"]
                if key in changes:
                    prior_label, prior = changes[key]
                    if not same(key[-1], prior["after"], change["after"]):
                        raise ValueError(f"第 {slide.index} 张 / 对象 {key[1]} / {key[-1]} 冲突"
                                         f"\n{prior_label} → {prior['after']!r}\n{label} → {change['after']!r}")
                else:
                    changes[key] = label, change
            except (KeyError, ValueError, OSError, TypeError) as exc:
                faults.append(f"{label}: {exc}")
        for row in plan.get("insertions", []):
            try:
                new = dict(row)
                key = new["key"].upper()
                if not TOKEN.fullmatch(key):
                    raise ValueError("新增页 key 需为稳定且唯一的标记")
                new["key"] = key
                anchor = new["after"]
                if isinstance(anchor, str):
                    if not anchor.startswith("@"):
                        raise ValueError("新增页 after 要用幻灯片 ID 或 @key")
                    new["after"] = "@" + anchor[1:].upper()
                elif not isinstance(anchor, int) or isinstance(anchor, bool) or anchor not in by_slide and anchor != 0:
                    raise ValueError(f"插页锚点 {anchor!r} 不存在")
                new["role"] = new.get("role", "CONTENT").upper()
                new["group"] = new.get("group", key).upper()
                if new["role"] not in ROLES or not TOKEN.fullmatch(new["group"]):
                    raise ValueError("插页角色或逻辑页组不合法")
                if "source" in new:
                    if not Path(new["source"]).is_file() or not isinstance(new.get("source_slide"), int):
                        raise ValueError("导入页需要现存的 source PPTX 和 source_slide 原生 ID")
                for f in ("title", "body", "notes"):
                    if f in new and not isinstance(new[f], str):
                        raise ValueError(f"新增页的 {f} 需要文本")
                if key in insertions and insertions[key][1] != new:
                    raise ValueError(f"新增页 {key} 的定义冲突：{insertions[key][0]} 与 {label}")
                insertions[key] = label, new
            except (KeyError, ValueError, TypeError) as exc:
                faults.append(f"{label}: {exc}")

    for sid, sh, field in changes:
        if field == "picture" and any(sid == s and sh == x and f != field for s, x, f in changes):
            faults.append(f"幻灯片 {sid} 的图片对象 {sh} 同时改了其他字段，请拆成先换图再定位两次")
    ordered = []
    pending = [v[1] for v in insertions.values()]
    available = set(previous)
    while pending:
        waiting = []
        for row in pending:
            anchor = row["after"]
            if isinstance(anchor, int) or anchor[1:] in available:
                ordered.append(row)
                available.add(row["key"])
            else:
                waiting.append(row)
        if len(waiting) == len(pending):
            faults.append(f"新增页锚点缺失或出现循环：{[r['key'] for r in waiting]}")
            break
        pending = waiting
    if faults:
        raise ValueError("\n\n".join(faults))
    return {"schema": SCHEMA, "changes": [row for _, row in changes.values()],
            "insertions": ordered}



def planned_order(slides: list[Slide], insertions: list[dict]) -> list[int | str]:
    """Keep each branch's chained inserts together at a shared anchor."""
    inserted = {s.tags[KEY]: s.id for s in slides if KEY in s.tags}
    children: dict[int | str, list[str]] = {}
    count = 0
    for row in insertions:
        key, anchor = row["key"], row["after"]
        if key in inserted:
            continue
        if isinstance(anchor, str):
            anchor = inserted.get(anchor[1:], anchor[1:])
        children.setdefault(anchor, []).append(key)
        count += 1
    order: list[int | str] = []

    def descendants(anchor):
        for key in children.get(anchor, []):
            order.append(key)
            descendants(key)

    descendants(0)
    for slide in slides:
        order.append(slide.id)
        descendants(slide.id)
    if len(order) != len(slides) + count:
        raise ValueError("插页顺序存在无法到达的锚点")
    return order

def capture(base: Path, edited: Path, namespace: str, assets: Path) -> dict:
    if not TOKEN.fullmatch(namespace):
        raise ValueError("capture --namespace 需要每个并行分支独有的短标记")
    originals = scan(base)
    updated = scan(edited)
    original_ids = {s.id for s in originals}
    if [s.id for s in updated if s.id in original_ids] != [s.id for s in originals]:
        raise ValueError("分支删除或移动了已有页面，请在汇总稿处理")
    result = {"schema": SCHEMA, "changes": [], "insertions": []}
    by_id = {s.id: s for s in updated}
    needed_assets = {}
    changes = result["changes"]

    def emit(slide, field, before, after, shape=None):
        if same(field, before, after):
            return
        patch = {"slide": slide.id, "field": field, "before": before, "after": after}
        if shape is not None:
            patch["shape"] = shape.id
        changes.append(patch)

    for before in originals:
        after = by_id[before.id]
        if (before.fixed, before.animation, before.transition, before.tags) != (
                after.fixed, after.animation, after.transition, after.tags):
            raise ValueError(f"第 {before.index} 张有页面外观、动画、过场或标签变更，需在主稿中原生整合")
        if before.other_notes != after.other_notes and before.notes and after.notes:
            raise ValueError(f"第 {before.index} 张有备注正文之外的修改")
        emit(before, "notes", before.notes, after.notes)
        shapes = {sh.id: sh for sh in after.shapes}
        paired = []
        for old in before.shapes:
            new = shapes.get(old.id)
            if new is None and old.can_replace_picture:
                possible = [sh for sh in after.shapes if sh.name == old.name and sh.id not in paired]
                new = possible[0] if len(possible) == 1 else None
            if new is None or old.name != new.name or old.kind != new.kind:
                raise ValueError(f"第 {before.index} 张有对象增删、改名或重新分组：{old.name}")
            paired.append(new.id)
            if old.signature == new.signature:
                continue
            if old.is_footer and old.bbox == new.bbox and old.without_text_and_geometry == new.without_text_and_geometry:
                continue   # footer text is derived from order, not a branch change
            if old.picture != new.picture:
                if not (old.can_replace_picture and new.can_replace_picture and old.bbox == new.bbox):
                    raise ValueError(f"第 {before.index} 张复杂换图需原生整合：{old.name}")
                p = assets / (new.picture + Path(new.picture_part).suffix)
                needed_assets[p] = new.picture_part
                emit(before, "picture", old.picture, {"file": str(p), "sha256": new.picture}, old)
                continue
            changed_text = old.text != new.text
            if changed_text:
                if (old.formulas or old.without_text_and_geometry != new.without_text_and_geometry
                        or not styles_preserved(old, new)):
                    raise ValueError(f"第 {before.index} 张公式或对象样式变更需原生整合：{old.name}")
                emit(before, "text", old.text, new.text, old)
            elif old.without_geometry != new.without_geometry:
                raise ValueError(f"第 {before.index} 张对象样式变更需原生整合：{old.name}")
            if old.bbox != new.bbox:
                if not old.bbox or not new.bbox:
                    raise ValueError(f"第 {before.index} 张占位符布局变更需原生整合：{old.name}")
                for field, lhs, rhs in zip(FIELDS, old.bbox, new.bbox):
                    emit(before, field, lhs, rhs, old)
        if paired != [s.id for s in after.shapes]:
            raise ValueError(f"第 {before.index} 张有对象层级或数量变更，需在主稿中原生整合")

    anchor = 0
    for s in updated:
        if s.id in original_ids:
            anchor = s.id
            continue
        key = f"{namespace}.{s.id}"
        role = s.tags.get(ROLE, "APPENDIX" if s.hidden else "DIVIDER" if s.divider else "CONTENT")
        result["insertions"].append({"key": key, "after": anchor, "source": str(edited),
                                     "source_slide": s.id, "role": role, "group": s.tags.get(GROUP, key)})
        anchor = f"@{key}"
    if needed_assets:
        assets.mkdir(parents=True, exist_ok=True)
        with ZipFile(edited) as archive:
            for p, part in needed_assets.items():
                p.write_bytes(archive.read(part))
    return result
