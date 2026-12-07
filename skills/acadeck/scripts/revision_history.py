"""Remember verified revisions and show intervening PowerPoint edits before writing."""
from __future__ import annotations

from contextlib import contextmanager
from datetime import datetime, timezone
import gzip
import json
import os
from pathlib import Path
import sys
import tempfile
import time

from revision_snapshot import Slide, scan

SCHEMA = "acadeck.revision-history/1"


@contextmanager
def temporary_pptx(deck: Path):
    # Use the same directory so relative links resolve identically in PowerPoint.
    fd, name = tempfile.mkstemp(dir=deck.parent, prefix=".acadeck-verify-", suffix=".pptx")
    os.close(fd)
    path = Path(name)
    path.unlink()
    try:
        yield path
    finally:
        # Office may release its Windows handle a moment after Close().
        for delay in (.04, .12, .3, .6):
            try:
                path.unlink(missing_ok=True)
                break
            except PermissionError:
                time.sleep(delay)
        else:
            print(f"acadeck：PowerPoint 还在占用预演文件 {path}", file=sys.stderr, flush=True)


def live_snapshot(deck: Path, presentation) -> list[Slide]:
    if presentation.Saved:
        return scan(deck)
    with temporary_pptx(deck) as copy:
        presentation.SaveCopyAs(str(copy), 24)  # ppSaveAsOpenXMLPresentation
        return scan(copy)


def records(slides: list[Slide]) -> dict[str, dict]:
    return {str(s.id): {
        "index": s.index, "title": s.title, "section": s.section, "hidden": s.hidden,
        "notes": s.notes, "other_notes": s.other_notes, "fixed": s.fixed,
        "animation": s.animation, "transition": s.transition,
        "shapes": [{
            "id": sh.id, "name": sh.name, "kind": sh.kind, "text": sh.text,
            "bbox": sh.bbox, "picture": sh.picture, "signature": sh.signature,
        } for sh in s.shapes if not sh.is_footer],
    } for s in slides}


def quote(text: str | None) -> str:
    text = (text or "").replace("\n", " ↵ ").replace("\v", " ↵ ")
    if len(text) > 106:
        text = f"{text[:71]}…{text[-28:]}"
    return json.dumps(text, ensure_ascii=False)


def change(label: str, old, new) -> str:
    if isinstance(old, str) or isinstance(new, str) or old is None or new is None:
        left, right = old or "", new or ""
        if left == right:
            return f"{label}已改"
        # For long passages, report the changed region, with surrounding context.
        if max(len(left), len(right)) > 106:
            start = 0
            while start < min(len(left), len(right)) and left[start] == right[start]:
                start += 1
            tail = 0
            while tail < min(len(left), len(right)) - start and left[-1-tail] == right[-1-tail]:
                tail += 1
            head = max(0, start - 16)
            left = ("…" if head else "") + left[head:len(left)-max(0, tail-16)]
            right = ("…" if head else "") + right[head:len(right)-max(0, tail-16)]
        return f"{label} {quote(left)} → {quote(right)}"
    return f"{label} {old} → {new}"


def box_label(box) -> str:
    if box is None:
        return "继承版式"
    return "、".join(f"{value:g}" for value in box) + " pt"


def changes_on(before: dict, current: dict) -> list[str]:
    lines = []
    for field, label in [("section", "章节"), ("notes", "讲稿备注")]:
        if before[field] != current[field]:
            lines.append(change(label, before[field], current[field]))
    if before["hidden"] != current["hidden"]:
        lines.append("已隐藏" if current["hidden"] else "已取消隐藏")
    for field, label in [
        ("other_notes", "备注页的其他对象"), ("fixed", "页面属性或背景"),
        ("transition", "切换"), ("animation", "动画"),
    ]:
        if before[field] != current[field]:
            lines.append(label + "已改")

    olds = {s["id"]: s for s in before["shapes"]}
    news = {s["id"]: s for s in current["shapes"]}
    old_layout = []
    for sid, old in olds.items():
        new = news.get(sid)
        if new is None:
            lines.append(f"删除对象 {quote(old['name'])}（ID {sid}）")
            continue
        old_layout.append(sid)
        label = f"对象 {quote(old['name'])}（ID {sid}）"
        details = []
        if old["name"] != new["name"]:
            details.append(change("名称", old["name"], new["name"]))
        if old["text"] != new["text"]:
            details.append(change("文字", old["text"], new["text"]))
        if old["bbox"] != new["bbox"]:
            details.append(f"位置/尺寸 {box_label(old['bbox'])} → {box_label(new['bbox'])}")
        if old["picture"] != new["picture"]:
            details.append("图片已换")
        if old["kind"] != new["kind"]:
            details.append(change("对象类型", old["kind"], new["kind"]))
        if not details and old["signature"] != new["signature"]:
            details.append("格式或对象内容已改")
        if details:
            lines.append(f"{label} {'；'.join(details)}")
    for sid, item in news.items():
        if sid not in olds:
            text = f" {quote(item['text'])}" if item["text"] else ""
            lines.append(f"新增对象 {quote(item['name'])}（ID {sid}）{text}")
    if [sid for sid in news if sid in olds] != old_layout:
        lines.append("对象叠放顺序已改")
    return lines


class RevisionHistory:
    def __init__(self, deck: Path, current: list[Slide], scope: set[int] | None) -> None:
        self.path = deck.parent / ".acadeck" / f"{deck.name}.history.json"
        self.archive = self.path.with_suffix(".snapshots")
        self.current = records(current)
        self.scope = None if scope is None else {str(sid) for sid in scope}
        self.previous, self.pending = self.read()

    def read(self) -> tuple[dict, dict]:
        if not self.path.is_file():
            return {}, {}
        try:
            data = json.loads(self.path.read_text(encoding="utf-8"))
            if data["schema"] != SCHEMA or not isinstance(data["latest"], dict) or not isinstance(data["pending"], dict):
                raise ValueError("snapshot format")
            return data["latest"], data["pending"]
        except (KeyError, ValueError, TypeError) as exc:
            raise ValueError(f"无法读取自动快照 {self.path}：{exc}") from exc

    def selected(self, sid: str) -> bool:
        return self.scope is None or sid in self.scope

    def original(self, sid: str) -> dict | None:
        return self.pending.get(sid, self.previous.get(sid))

    def report(self) -> None:
        if not self.previous:
            print("acadeck 自动 diff：这份稿件还没有 Agent 快照，本次核验通过后将建立基线。", file=sys.stderr, flush=True)
            return
        lines = []
        old_ids = list(self.previous)
        new_ids = list(self.current)
        if [sid for sid in old_ids if sid in self.current] != [sid for sid in new_ids if sid in self.previous]:
            lines.append("已有页面的相对顺序已改。")
        for sid in old_ids:
            if sid not in self.current:
                old = self.previous[sid]
                lines.append(f"删除第 {old['index']} 张（ID {sid}）{quote(old['title'])}")
        for sid, current in self.current.items():
            if sid not in self.previous:
                lines.append(f"新增第 {current['index']} 张（ID {sid}）{quote(current['title'])}")
            if not self.selected(sid):
                continue
            old = self.original(sid)
            if old is None and sid in self.pending and sid in self.previous:
                lines.append(f"第 {current['index']} 张（ID {sid}）{quote(current['title'])} 是上次改其他页前新增的页。")
            if old is None:
                continue
            details = changes_on(old, current)
            if details:
                lines.append(f"第 {current['index']} 张（ID {sid}）{quote(current['title'])}")
                lines.extend(f"  - {item}" for item in details)
        if lines:
            print("acadeck 自动 diff · 以下是上次 Agent 保存以后、这次操作之前的修改", file=sys.stderr, flush=True)
            print("\n".join(lines), file=sys.stderr, flush=True)
        else:
            print("acadeck 自动 diff：目标页与上次记录一致，未发现人工修改。", file=sys.stderr, flush=True)

    def record_saved(self, slides: list[Slide]) -> None:
        latest = records(slides)
        pending = {}
        if self.previous:
            for sid, before in self.current.items():
                if self.selected(sid) or sid not in latest:
                    continue
                original = self.original(sid)
                if original is None or changes_on(original, before):
                    pending[sid] = original
        self.archive.mkdir(parents=True, exist_ok=True)
        stamp = datetime.now(timezone.utc).strftime("%Y%m%dT%H%M%S%fZ")
        snapshot = {"schema": SCHEMA, "saved_utc": stamp, "latest": latest}
        with gzip.open(self.archive / f"{stamp}.json.gz", "wt", encoding="utf-8") as f:
            json.dump(snapshot, f, ensure_ascii=False, separators=(",", ":"))
        data = {"schema": SCHEMA, "latest": latest, "pending": pending}
        with tempfile.NamedTemporaryFile(dir=self.path.parent, prefix=".history-", suffix=".tmp",
                                         mode="w", encoding="utf-8", delete=False) as f:
            draft = Path(f.name)
            json.dump(data, f, ensure_ascii=False, indent=2)
            f.write("\n")
        try:
            draft.replace(self.path)
        finally:
            draft.unlink(missing_ok=True)
