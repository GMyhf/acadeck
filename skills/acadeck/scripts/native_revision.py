#!/usr/bin/env python
"""Inspect, merge, and apply guarded revisions to a native PowerPoint deck."""
from __future__ import annotations

import argparse
from copy import deepcopy
import json
import os
from pathlib import Path
import sys
from zipfile import BadZipFile

from deck_sync import assignments, export, output_paths
from revision_history import RevisionHistory, temporary_pptx
from revision_plan import capture, load, merge, planned_order, same, write
from revision_snapshot import FIELDS, FOOTER, GROUP, KEY, ROLE, Slide, describe, lookup_shape, scan, styles_preserved


def notes_range(slide):
    for sh in slide.NotesPage.Shapes.Placeholders:
        if int(sh.PlaceholderFormat.Type) == 2:  # ppPlaceholderBody
            return sh.TextFrame.TextRange
    raise ValueError(f"第 {slide.SlideIndex} 张没有原生讲稿备注占位符")


def com_shape(slide, sid: int):
    return next(sh for sh in slide.Shapes if int(sh.Id) == sid)


def set_tag(slide, key: str, value: str) -> None:
    if str(slide.Tags(key)) != value:
        slide.Tags.Add(key, value)


def native_text(value: str) -> str:
    return value.replace("\r\n", "\n").replace("\r", "\n").replace("\n", "\r")


def utf16_length(value: str) -> int:
    return len(value.encode("utf-16-le")) // 2


def replace_text(text_range, value: str) -> None:
    """Edit the differing range so surrounding formatted runs survive."""
    before = str(text_range.Text)
    after = native_text(value)
    if before == after:
        return
    head = 0
    while head < min(len(before), len(after)) and before[head] == after[head]:
        head += 1
    tail = 0
    while tail < min(len(before), len(after)) - head and before[-1 - tail] == after[-1 - tail]:
        tail += 1
    removed = before[head:len(before)-tail]
    new = after[head:len(after)-tail]
    start = utf16_length(before[:head])
    if removed:
        text_range.Characters(start + 1, utf16_length(removed)).Text = new
    elif start:
        text_range.Characters(start, 1).InsertAfter(new)
    else:
        text_range.InsertBefore(new)


def replace_picture(drv, slide, old, path: str) -> None:
    position, name = int(old.ZOrderPosition), str(old.Name)
    new = drv.add_picture(slide, path, old.Left, old.Top, old.Width, old.Height)
    new.Name = name
    new.Rotation = old.Rotation
    new.LockAspectRatio = old.LockAspectRatio
    new.AlternativeText = old.AlternativeText
    new.Title = old.Title
    new.Visible = old.Visible
    old.Delete()
    while int(new.ZOrderPosition) > position:
        prior = int(new.ZOrderPosition)
        new.ZOrder(3)  # msoSendBackward
        if int(new.ZOrderPosition) >= prior:
            raise RuntimeError(f"换图后 PowerPoint 无法恢复 {name!r} 的层级")


def apply_object_changes(drv, deck, base: list[Slide], plan: dict) -> None:
    slides = {s.id: s for s in base}
    for row in plan["changes"]:
        slide, field, value = slides[row["slide"]], row["field"], row["after"]
        current = deck.Slides.FindBySlideID(slide.id)
        if field == "notes":
            if slide.notes != value:
                replace_text(notes_range(current), value)
        elif field in ("group", "role"):
            key = GROUP if field == "group" else ROLE
            set_tag(current, key, value)
            if field == "role":
                current.SlideShowTransition.Hidden = -1 if value == "APPENDIX" else 0
        else:
            old = lookup_shape(slide, row["shape"])
            sh = com_shape(current, old.id)
            if field == "text":
                replace_text(sh.TextFrame.TextRange, value)
            elif field == "picture" and old.picture != value["sha256"]:
                replace_picture(drv, current, sh, value["file"])
            elif field in FIELDS and not same(field, old.bbox[FIELDS.index(field)], value):
                lock = sh.LockAspectRatio
                unlock = field in ("width", "height") and bool(lock)
                if unlock:
                    sh.LockAspectRatio = 0
                setattr(sh, field.title(), float(value))
                if unlock:
                    sh.LockAspectRatio = lock


def role_tag(slide, role: str) -> None:
    set_tag(slide, ROLE, role)
    slide.SlideShowTransition.Hidden = -1 if role == "APPENDIX" else 0


def insert_pages(drv, deck, base: list[Slide], plan: dict, attached: dict[Path, list[Slide]]) -> dict[str, int]:
    existing = {s.tags[KEY]: s.id for s in base if KEY in s.tags}
    by_key = {row["key"]: row for row in plan["insertions"]}
    prior = 0
    for key in planned_order(base, plan["insertions"]):
        if isinstance(key, int):
            prior = key
            continue
        row = by_key[key]
        index = int(deck.Slides.FindBySlideID(prior).SlideIndex) if prior else 0
        if "source" in row:
            path = Path(row["source"])
            donor = next(s for s in attached[path] if s.id == row["source_slide"])
            if deck.Slides.InsertFromFile(str(path), index, donor.index, donor.index) != 1:
                raise ValueError(f"PowerPoint 没有完整导入 {path} 第 {donor.index} 张")
            slide = deck.Slides(index + 1)
        else:
            slide = drv.add_slide(deck, index=index + 1)
            sw = float(deck.PageSetup.SlideWidth)
            if row.get("title"):
                drv.add_textbox(slide, 50, 36, sw - 100, 56, text=row["title"], size=32,
                                bold=True, name="acadeck-title")
            if row.get("body"):
                drv.add_textbox(slide, 50, 112, sw - 100, 115, text=row["body"], size=23,
                                name="acadeck-body")
        if "notes" in row:
            replace_text(notes_range(slide), row["notes"])
        set_tag(slide, KEY, key)
        set_tag(slide, GROUP, row["group"])
        role_tag(slide, row["role"])
        prior = existing[key] = int(slide.SlideID)
    return existing


def apply_in_powerpoint(drv, deck, base: list[Slide], plan: dict,
                        attached: dict[Path, list[Slide]], sync: bool, mode: str, start: int) -> None:
    # Persist inferred groups before insertion so an old repeated page number
    # can never make the next insertion attach to the wrong animation group.
    inherited = assignments(base, mode, start) if sync else {}
    if sync:
        for s in base:
            slide = deck.Slides.FindBySlideID(s.id)
            set_tag(slide, GROUP, inherited[s.id].group)
            set_tag(slide, ROLE, inherited[s.id].role)
    apply_object_changes(drv, deck, base, plan)
    now = insert_pages(drv, deck, base, plan, attached)
    if not sync:
        return
    latest = {s.id: deepcopy(s) for s in base}
    for row in plan["changes"]:
        if row["field"] in ("role", "group"):
            latest[row["slide"]].tags[ROLE if row["field"] == "role" else GROUP] = row["after"]
    for sid, page in inherited.items():
        latest[sid].tags.setdefault(GROUP, page.group)
        latest[sid].tags.setdefault(ROLE, page.role)
    for row in plan["insertions"]:
        sid = now[row["key"]]
        if sid not in latest:
            latest[sid] = Slide(sid, 0, "", "", False, False, "", "",
                                {GROUP: row["group"], ROLE: row["role"], KEY: row["key"]}, [], "", "", "")
    order = []
    for slide in deck.Slides:
        s = latest[int(slide.SlideID)]
        s.index = int(slide.SlideIndex)
        order.append(s)
    paging = assignments(order, mode, start)
    for slide in deck.Slides:
        s = latest[int(slide.SlideID)]
        footer = paging[s.id].footer
        targets = [sh for sh in slide.Shapes if FOOTER.search(str(sh.Name))]
        if len(targets) > 1:
            raise ValueError(f"第 {s.index} 张有多个页码对象，需先明确使用哪一个")
        if not footer:
            if targets:
                targets[0].Delete()
        elif targets:
            replace_text(targets[0].TextFrame.TextRange, footer)
        else:
            width, height = float(deck.PageSetup.SlideWidth), float(deck.PageSetup.SlideHeight)
            obj = drv.add_textbox(slide, width - 85, height - 30, 32, 16, text=footer,
                                  size=11, name="acadeck-pagenum-fine", autofit=False)
            obj.TextFrame.TextRange.ParagraphFormat.Alignment = 3


def verify(before: list[Slide], saved: list[Slide], plan: dict,
           attached: dict[Path, list[Slide]], *, sync: bool, mode: str, start: int) -> None:
    old_by_id = {s.id: s for s in before}
    by_id = {s.id: s for s in saved}
    if [s.id for s in saved if s.id in old_by_id] != list(old_by_id):
        raise ValueError("复核发现已有幻灯片丢失或顺序改变")
    requested = {row["key"] for row in plan["insertions"]}
    if {s.tags.get(KEY) for s in saved if s.id not in old_by_id} != requested - {
            s.tags.get(KEY) for s in before}:
        raise ValueError("新增幻灯片与修改单不一致")
    paging = assignments(saved, mode, start) if sync else {}
    by_target = {(row["slide"], row.get("shape"), row["field"]): row["after"]
                 for row in plan["changes"]}
    if sync:
        for s in saved:
            labels = [sh.text for sh in s.footers]
            footer = paging[s.id].footer
            if labels != ([footer] if footer else []):
                raise ValueError(f"第 {s.index} 张的页码保存复核失败：{labels}，预期 {footer!r}")

    for sid, old in old_by_id.items():
        current = by_id[sid]
        prefix = f"第 {current.index} 张（ID {sid}）"
        if (current.animation, current.transition, current.fixed) != (old.animation, old.transition, old.fixed):
            raise ValueError(f"{prefix} 的动画、切换或页面属性意外改变")
        expected_role = by_target.get((sid, None, "role"), old.tags.get(ROLE))
        expected_hidden = (expected_role == "APPENDIX") if (sid, None, "role") in by_target else old.hidden
        if current.hidden != expected_hidden:
            raise ValueError(f"{prefix} 隐藏状态与修改单不符")
        if any(old.tags.get(key) != current.tags.get(key)
               for key in (set(old.tags) | set(current.tags)) - {GROUP, ROLE}):
            raise ValueError(f"{prefix} 原有原生标签意外改变")
        for field, key in (("role", ROLE), ("group", GROUP)):
            if (sid, None, field) in by_target and current.tags.get(key) != by_target[(sid, None, field)]:
                raise ValueError(f"{prefix} 的 {field} 保存复核失败")
        expected_notes = by_target.get((sid, None, "notes"), old.notes)
        if current.notes != expected_notes:
            raise ValueError(f"{prefix} 的备注正文与预期不符")
        if old.other_notes and current.other_notes != old.other_notes:
            raise ValueError(f"{prefix} 的备注其他对象意外改变")
        def compared(s):
            return [sh for sh in s.shapes if not (sync and sh.is_footer)]
        current_objects = compared(current)
        current_ids = {sh.id: sh for sh in current_objects}
        order = []
        for shape in compared(old):
            fields = {f: by_target[(sid, shape.id, f)] for f in ("picture", "text", *FIELDS)
                      if (sid, shape.id, f) in by_target}
            effective = fields.get("picture", {}).get("sha256")
            sh = current_ids.get(shape.id) if not effective or effective == shape.picture \
                else lookup_shape(current, shape.name)
            if sh is None or sh.name != shape.name or sh.kind != shape.kind:
                raise ValueError(f"{prefix} 对象 {shape.name!r} 丢失或类型改变")
            order.append(sh.id)
            if not fields and sh.signature != shape.signature:
                raise ValueError(f"{prefix} 未选中的对象 {shape.name!r} 意外改变")
            if "text" in fields:
                if (sh.text != fields["text"] or sh.without_text_and_geometry != shape.without_text_and_geometry
                        or not styles_preserved(shape, sh)):
                    raise ValueError(f"{prefix} 文本 {shape.name!r} 保存复核失败")
            elif not effective and sh.without_geometry != shape.without_geometry:
                raise ValueError(f"{prefix} 对象 {shape.name!r} 的非几何内容意外改变")
            if effective and sh.picture != effective:
                raise ValueError(f"{prefix} 图片 {shape.name!r} 的保存内容与输入不同")
            if shape.bbox is not None:
                want = [fields.get(f, v) for f, v in zip(FIELDS, shape.bbox)]
                if sh.bbox is None or not all(same(f, v, w) for f, v, w in zip(FIELDS, sh.bbox, want)):
                    raise ValueError(f"{prefix} 对象 {shape.name!r} 的边界框与预期不符")
        if order != [sh.id for sh in current_objects]:
            raise ValueError(f"{prefix} 对象数量或层级意外改变")

    inserted = {s.tags.get(KEY): s for s in saved if s.tags.get(KEY)}
    after_ids = [i if isinstance(i, int) else inserted[i].id
                 for i in planned_order(before, plan["insertions"])]
    for row in plan["insertions"]:
        s = inserted[row["key"]]
        if s.tags.get(GROUP) != row["group"] or s.tags.get(ROLE) != row["role"]:
            raise ValueError(f"{row['key']} 的页组或角色保存复核失败")
        if "source" in row and s.id not in old_by_id:
            donor = next(x for x in attached[Path(row["source"])] if x.id == row["source_slide"])
            original_objects = [(sh.name, sh.kind, sh.bbox, sh.text, sh.picture, sh.formulas)
                                for sh in donor.shapes if not sh.is_footer]
            imported_objects = [(sh.name, sh.kind, sh.bbox, sh.text, sh.picture, sh.formulas)
                                for sh in s.shapes if not sh.is_footer]
            if (original_objects != imported_objects or donor.animation != s.animation
                    or donor.transition != s.transition
                    or s.notes != row.get("notes", donor.notes)):
                raise ValueError(f"{row['key']} 的原生导入改变了内容、备注、动画或切换")
        if ("title" in row and s.title != row["title"] or "notes" in row and s.notes != row["notes"]
                or "body" in row and row["body"] and lookup_shape(s, "acadeck-body").text != row["body"]):
            raise ValueError(f"{row['key']} 的新增页文本保存复核失败")
    if after_ids != [s.id for s in saved]:
        raise ValueError("新增页未插到修改单指定的位置")


def native_apply(path: Path, plans: list[tuple[str, dict]], args) -> int:
    from ppt_driver import PowerPointDriver

    os.environ["ACADECK_SINGLE_WINDOW"] = "0"
    sync = args.sync or args.command == "sync" or any(p.get("insertions") for _, p in plans)
    sync = sync or any(c["field"] in ("group", "role") for _, p in plans for c in p.get("changes", []))
    outputs = output_paths(path, args.outline, args.script)
    with PowerPointDriver() as drv, temporary_pptx(path) as trial_path, temporary_pptx(path) as current_path:
        deck = drv.open(str(path), with_window=not drv.hide_window)
        if deck.ReadOnly:
            raise ValueError("当前演示文稿为只读，无法原生写回")
        deck.SaveCopyAs(str(trial_path), 24)  # ppSaveAsOpenXMLPresentation
        before = scan(trial_path, check_package=True)
        scope = None if args.command == "sync" else {
            item["slide"] for _, patch in plans for item in patch.get("changes", [])
        } | {
            row["after"] for _, patch in plans for row in patch.get("insertions", [])
            if isinstance(row["after"], int) and row["after"] != 0
        }
        history = RevisionHistory(path, before, scope)
        history.report()
        plan = merge(before, plans)
        attached = {Path(row["source"]): scan(Path(row["source"]))
                    for row in plan["insertions"] if "source" in row}
        for row in plan["insertions"]:
            if "source" in row and not any(s.id == row["source_slide"] for s in attached[Path(row["source"])]):
                raise ValueError(f"找不到导入页 {row['source_slide']}：{row['source']}")
        trial = drv.open(str(trial_path), with_window=False)
        try:
            apply_in_powerpoint(drv, trial, before, plan, attached, sync, args.numbering, args.start)
            drv.save(trial, str(trial_path))
            verify(before, scan(trial_path, check_package=True), plan, attached, sync=sync,
                   mode=args.numbering, start=args.start)
        finally:
            drv.close(trial)

        # A human can edit even while the COM lease is held. Confirm the live baseline
        # has not changed during trial verification.
        deck.SaveCopyAs(str(current_path), 24)
        if scan(current_path) != before:
            raise ValueError("预演期间原稿有新改动，已保留其当前状态；请按最新版本重新合并")
        apply_in_powerpoint(drv, deck, before, plan, attached, sync, args.numbering, args.start)
        drv.save(deck, str(path))
        final = scan(path, check_package=True)
        verify(before, final, plan, attached, sync=sync, mode=args.numbering, start=args.start)
        history.record_saved(final)
        if args.preview:
            args.preview.mkdir(parents=True, exist_ok=True)
            altered = {row["slide"] for row in plan["changes"]}
            keys = {row["key"] for row in plan["insertions"]}
            for s in final:
                if s.id in altered or s.tags.get(KEY) in keys:
                    drv.export_page(deck.Slides.FindBySlideID(s.id), str(args.preview / f"{s.id}.png"), 1280, 720)
    if sync or args.outline is not None or args.script is not None:
        export(final, assignments(final, args.numbering, args.start), *outputs)
    print(f"已原生保存并核验 {len(plan['changes'])} 项对象修改、{len(plan['insertions'])} 项插页指令")
    return 0


def main() -> int:
    for stream in (sys.stdout, sys.stderr):
        stream.reconfigure(encoding="utf-8")
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--deck", required=True, type=Path)
    modes = parser.add_subparsers(dest="command", required=True)
    inspect = modes.add_parser("inspect", help="读出原生 SlideID、形状 ID、当前值")
    inspect.add_argument("--slide", type=int)
    inspect.add_argument("--out", type=Path)
    cap = modes.add_parser("capture", help="从一份 PowerPoint 分支提取受支持的修改")
    cap.add_argument("edited", type=Path)
    cap.add_argument("--namespace", required=True)
    cap.add_argument("--out", type=Path, required=True)
    m = modes.add_parser("merge", help="合并修改单并显示冲突，暂不写 PPTX")
    m.add_argument("plans", nargs="+", type=Path)
    m.add_argument("--out", type=Path, required=True)
    a = modes.add_parser("apply", help="预演后对原生 PPTX 应用一个或多个修改单")
    a.add_argument("plans", nargs="+", type=Path)
    sync = modes.add_parser("sync", help="从原生 PPTX 同步页码、提纲及讲稿")
    for p in (a, sync):
        p.add_argument("--sync", action="store_true")
        p.add_argument("--numbering", default="shared", choices=["shared", "first"])
        p.add_argument("--start", default=1, type=int)
        p.add_argument("--outline", type=Path)
        p.add_argument("--script", type=Path)
        p.add_argument("--preview", type=Path)
    args = parser.parse_args()
    path = args.deck.resolve()
    try:
        if path.suffix.lower() != ".pptx" or not path.is_file():
            raise ValueError("请提供现有 .pptx")
        if getattr(args, "out", None) and args.out.suffix.lower() != ".json":
            raise ValueError("inspect、capture、merge 的输出需为 .json")
        if args.command == "inspect":
            current = scan(path)
            RevisionHistory(path, current, {args.slide} if args.slide is not None else None).report()
            data = describe([s for s in current if args.slide is None or s.id == args.slide])
            text = json.dumps(data, ensure_ascii=False, indent=2) + "\n"
            if args.out:
                args.out.parent.mkdir(parents=True, exist_ok=True)
                args.out.write_text(text, encoding="utf-8")
            else:
                print(text, end="")
        elif args.command == "capture":
            write(args.out, capture(path, args.edited.resolve(), args.namespace,
                                    args.out.resolve().with_suffix(".assets")))
        elif args.command == "merge":
            write(args.out, merge(scan(path), [(str(p), load(p)) for p in args.plans]))
        else:
            plans = [(str(p), load(p)) for p in getattr(args, "plans", [])]
            return native_apply(path, plans, args)
    except (BadZipFile, OSError, ValueError, RuntimeError) as exc:
        print(f"acadeck: {exc}", file=sys.stderr)
        return 2
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
