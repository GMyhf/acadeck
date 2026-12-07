#!/usr/bin/env python
"""Find and stage an icon from the curated acadeck set.

The executing agent thinks in Chinese ("我要一个温度计的图标"), while the files
are named in English. This tool bridges that: it searches the Chinese tags and
prints the file to use, with the usage warning attached.

Usage
-----
    python icon_pick.py --search 温度
    python icon_pick.py --for rig-page
    python icon_pick.py --list
    python icon_pick.py --copy thermometer --to work/assets/icons

Exit codes: 0 found, 1 nothing matched, 2 bad input.
"""
from __future__ import annotations

import argparse
import json
import shutil
import sys
from pathlib import Path

ICON_DIR = Path(__file__).resolve().parent.parent / "assets" / "icons"
INDEX = ICON_DIR / "index.json"

# 页面角色 -> 候选图标（按优先级）
ROLE_HINTS: dict[str, list[str]] = {
    "cover": ["atom", "magnet", "flask"],
    "divider": ["arrow-right-long", "diagram-project"],
    "rig-page": ["microscope", "gauge", "ruler", "compass-drafting"],
    "theory-page": ["square-root-variable", "equals", "infinity"],
    "data-page": ["chart-line", "chart-bar", "table", "calculator"],
    "error-page": ["circle-exclamation", "triangle-exclamation", "percent"],
    "conclusion": ["lightbulb", "flag", "bullseye"],
    "references": ["book", "book-open", "quote-left", "file-lines"],
    "simulation": ["code", "calculator", "cubes"],
    "flow": ["diagram-project", "diagram-successor", "sitemap", "timeline"],
}


def _force_utf8_stdout() -> None:
    for stream in (sys.stdout, sys.stderr):
        enc = (getattr(stream, "encoding", "") or "").lower().replace("-", "")
        if enc != "utf8":
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")  # type: ignore[union-attr]
            except (AttributeError, ValueError):
                pass


def load() -> dict:
    if not INDEX.is_file():
        raise SystemExit(f"ERROR: icon index missing at {INDEX}; run build_icons.py first")
    return json.loads(INDEX.read_text(encoding="utf-8"))


def describe(icon: dict) -> str:
    tags = "/".join(icon["tags_zh"])
    return (f"{icon['name']:22s} {icon['name_zh']:6s} [{tags}]\n"
            f"{'':22s} 建议：{icon['advice_zh']}")


def search(index: dict, term: str, limit: int) -> list[dict]:
    t = term.strip().lower()
    if not t:
        return []
    scored: list[tuple[int, dict]] = []
    for icon in index["icons"]:
        score = 0
        if t == icon["name"].lower() or t == icon["name_zh"]:
            score = 3
        elif t in icon["name_zh"] or t in icon["name"].lower():
            score = 2
        elif any(t in tag.lower() for tag in icon["tags_zh"]):
            score = 1
        elif t in str(icon.get("label", "")).lower():
            score = 1
        if score:
            scored.append((score, icon))
    scored.sort(key=lambda p: (-p[0], p[1]["name"]))
    return [icon for _s, icon in scored[:limit]]


def recolour_svg(text: str, color: str) -> str:
    """Force a single colour onto a monochrome SVG.

    The bundled icons have no ``fill`` on the root, so paths default to black and
    cannot be recoloured after insertion (a picture is a picture). Writing the
    fill into the SVG *before* inserting is therefore the only way to match a
    theme colour.
    """
    hex_color = "#" + color.strip().lstrip("#").upper()
    import re as _re
    # set (or add) fill on the root so every path without its own fill inherits
    if _re.search(r'<svg[^>]*\sfill="', text):
        text = _re.sub(r'(<svg[^>]*?)\sfill="[^"]*"', r' fill="' + hex_color + '"', text, count=1)
    else:
        text = text.replace("<svg", f'<svg fill="{hex_color}"', 1)
    return text


def main(argv: list[str] | None = None) -> int:
    _force_utf8_stdout()
    ap = argparse.ArgumentParser(description="Search the curated acadeck icon set.")
    ap.add_argument("--search", help="关键词（中文或英文）")
    ap.add_argument("--for", dest="role", help=f"页面角色，可选：{', '.join(ROLE_HINTS)}")
    ap.add_argument("--list", action="store_true", help="列出全部图标")
    ap.add_argument("--copy", help="把某个图标复制出来")
    ap.add_argument("--to", help="复制目标目录")
    ap.add_argument("--limit", type=int, default=8)
    ap.add_argument("--color", help="把图标染成该颜色（RRGGBB）后复制，需要 --copy 与 --to")
    args = ap.parse_args(argv)

    index = load()

    if args.copy:
        src = ICON_DIR / f"{args.copy}.svg"
        if not src.is_file():
            print(f"ERROR: no such icon: {args.copy}", file=sys.stderr)
            return 1
        dest_dir = Path(args.to) if args.to else Path(".")
        dest_dir.mkdir(parents=True, exist_ok=True)
        if args.color:
            out = dest_dir / f"{src.stem}-{args.color.strip('#').lower()}.svg"
            out.write_text(recolour_svg(src.read_text(encoding="utf-8"), args.color),
                           encoding="utf-8")
            print(f"copied + recoloured: {out}")
        else:
            shutil.copyfile(src, dest_dir / src.name)
            print(f"copied: {dest_dir / src.name}")
        for icon in index["icons"]:
            if icon["name"] == args.copy:
                print(f"建议：{icon['advice_zh']}")
        return 0

    if args.role:
        names = ROLE_HINTS.get(args.role)
        if not names:
            print(f"ERROR: unknown role {args.role!r}; try one of: {', '.join(ROLE_HINTS)}",
                  file=sys.stderr)
            return 2
        by_name = {i["name"]: i for i in index["icons"]}
        print(f"角色 {args.role} 的候选图标：\n")
        for name in names:
            icon = by_name.get(name)
            if icon:
                print(describe(icon) + "\n")
        print("提示：每页 ≤1 个图标；图标不得替代文字标签。")
        return 0

    if args.list:
        for icon in index["icons"]:
            print(f"{icon['name']:22s} {icon['name_zh']:6s} {'/'.join(icon['tags_zh'])}")
        print(f"\n共 {index['count']} 个；源：{index['source']}；许可：{index['license']['icons']}")
        return 0

    if args.search:
        hits = search(index, args.search, args.limit)
        if not hits:
            print(f"未找到与 {args.search!r} 匹配的图标。试试 --list 或换关键词。")
            return 1
        for icon in hits:
            print(describe(icon) + "\n")
        print(f"共 {len(hits)} 个候选；取用时：--copy <name> --to <dir>")
        return 0

    ap.print_help()
    return 2


if __name__ == "__main__":
    raise SystemExit(main())
