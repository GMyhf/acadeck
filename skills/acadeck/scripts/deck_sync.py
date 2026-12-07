"""Logical page groups and Markdown exported from the saved native deck."""
from __future__ import annotations

import re
from dataclasses import dataclass
from pathlib import Path

from revision_snapshot import GROUP, ROLE, Slide

NOTE_HEADER = re.compile(r"^汇报人\s*(.+?)\s*·\s*(\d+)\s*秒(?:\n|$)")


@dataclass(frozen=True)
class LogicalPage:
    group: str
    role: str
    number: str
    footer: str


def assignments(slides: list[Slide], mode: str = "shared", start: int = 1) -> dict[int, LogicalPage]:
    result = {}
    revision_group = ""
    old_number = ""
    number = start - 1
    chapter = 0
    used = set()
    for s in slides:
        footer = (s.footers[0].text or "").strip() if s.footers else ""
        footer = footer if footer.isdecimal() else ""
        role = s.tags.get(ROLE, "APPENDIX" if s.hidden else "DIVIDER" if s.divider else
                          "COVER" if s.index == 1 and not footer else "CONTENT")
        group = s.tags.get(GROUP, f"S-{s.id}")
        if role == "CONTENT" and GROUP not in s.tags and revision_group and footer and footer == old_number:
            group = revision_group
        if role in ("CONTENT", "COVER"):
            first = group != revision_group
            if first:
                if group in used:
                    raise ValueError(f"逻辑组 {group} 出现在不连续的页中")
                used.add(group)
                number += 1
            shown = f"{number:02d}" if role == "CONTENT" and (mode == "shared" or first) else ""
            result[s.id] = LogicalPage(group, role, str(number), shown)
            revision_group, old_number = group, footer
        elif role == "APPENDIX":
            chapter += 1
            result[s.id] = LogicalPage(group, role, f"附 {chapter}", f"附 {chapter}")
            revision_group = old_number = ""
        else:
            result[s.id] = LogicalPage(group, role, "", "")
            revision_group = old_number = ""
    return result


def output_paths(deck: Path, outline: Path | None, speech: Path | None) -> tuple[Path, Path]:
    out = outline or deck.with_suffix(".outline.md")
    talk = speech or deck.with_suffix(".speaker-notes.md")
    if any(p.suffix.lower() != ".md" for p in (out, talk)):
        raise ValueError("提纲和讲稿输出路径需为 .md")
    if len({p.resolve() for p in (deck, out, talk)}) != 3:
        raise ValueError("原稿、提纲、讲稿要用各自的路径")
    return out, talk


def export(slides: list[Slide], pages: dict[int, LogicalPage], outline: Path, speech: Path) -> None:
    title = slides[0].title or "演示文稿"
    agenda = [f"# {title}", "", "| 实际张数 | 逻辑页 | 章节 | 标题 |",
              "|---:|---:|---|---|"]
    blocks, seconds, speakers = [], 0, {}
    current = ""
    for s in slides:
        page = pages[s.id]
        name = (s.title or "（无标题）").replace("|", r"\|").replace("\n", " ")
        label = "备查" if page.role == "APPENDIX" else s.section or (
            "过场" if page.role == "DIVIDER" else "")
        agenda.append(f"| {s.index} | {page.number or '—'} | {label} | {name} |")
        if page.role == "APPENDIX" or not s.notes.strip():
            continue
        head = NOTE_HEADER.match(s.notes)
        if head:
            owner, duration = head.group(1), int(head.group(2))
            if duration == 0:
                continue
            body = s.notes[head.end():].lstrip("\n")
            seconds += duration
            speakers[owner] = speakers.get(owner, 0) + duration
            if owner != current:
                blocks.extend([f"## 汇报人{owner}", ""])
                current = owner
        else:
            duration, body = None, s.notes
        page_label = f"第 {page.number} 页" if page.number else f"第 {s.index} 张"
        suffix = f"（{duration} 秒）" if duration is not None else ""
        blocks.extend([f"### {page_label}　{name}{suffix}", "", body, ""])
    runtime = f"已标注讲稿时长 {seconds // 60} 分 {seconds % 60:02d} 秒。"
    if speakers:
        runtime += " 各人用时 " + "、".join(f"{who} {n // 60}:{n % 60:02d}" for who, n in speakers.items()) + "。"
    for path, lines in ((outline, agenda),
                        (speech, [f"# {title} · 讲稿", "", runtime, "", *blocks])):
        path.parent.mkdir(parents=True, exist_ok=True)
        name = path.with_name(f".{path.name}.tmp")
        name.write_text("\n".join(lines).rstrip() + "\n", encoding="utf-8")
        name.replace(path)
