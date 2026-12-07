#!/usr/bin/env python
"""Prepare PPTX revision worktrees and review commits or PRs without checking them out."""
from __future__ import annotations

import argparse
import hashlib
import json
from pathlib import Path, PurePosixPath
import re
import shutil
import subprocess
import sys
from tempfile import mkdtemp
from zipfile import BadZipFile

from revision_plan import load, merge, write
from revision_snapshot import scan

SAFE_NAME = re.compile(r"[A-Za-z0-9][A-Za-z0-9_.-]{0,63}\Z")
ASSET_TYPES = {".png", ".jpg", ".jpeg", ".bmp", ".gif", ".tif", ".tiff", ".pptx"}
SIZE_LIMIT = 24_000_000
SAFE_ASSET = re.compile(r"[A-Za-z0-9][A-Za-z0-9_.-]{0,119}\Z")
RESERVED = re.compile(r"(?:CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9])\Z", re.I)


def run(*argv, cwd=None, capture=True):
    result = subprocess.run(argv, cwd=cwd, capture_output=capture, check=False)
    if result.returncode:
        reason = result.stderr.decode("utf-8", errors="replace").strip() if capture else ""
        raise ValueError(f"{' '.join(argv[:3])} failed ({result.returncode}) {reason}".strip())
    return result.stdout if capture else b""


def git(*args, cwd=None):
    return run("git", *args, cwd=cwd)


def revision(ref):
    return git("rev-parse", "--verify", "--end-of-options", ref + "^{commit}").decode().strip()


def workspace(name, base, deck=None):
    if not SAFE_NAME.fullmatch(name):
        raise ValueError("use a short worktree name containing letters, digits, dots or hyphens")
    repo = Path(git("rev-parse", "--path-format=absolute", "--git-common-dir").decode("utf-8").strip()).parent.name
    root = Path.home() / ".codex" / "worktrees"
    target = root / name / repo
    if target.exists():
        raise ValueError(f"worktree already exists: {target}")
    if deck is not None and (deck.suffix.lower() != ".pptx" or not deck.is_file()):
        raise ValueError("the optional deck must be a local .pptx")
    git("worktree", "add", "-b", f"slides/{name}", str(target), revision(base))
    if deck:
        # The human/editor works on a local disposable copy; no source file is modified.
        copies = target / ".acadeck"
        copies.mkdir(exist_ok=False)
        shutil.copyfile(deck, copies / "base.pptx")
        shutil.copyfile(deck, copies / "editing.pptx")
    return target


def open_pr(base, title, body):
    # This command only proposes an already committed branch. Its title and body
    # are explicit arguments; Git and GitHub own the actual PR lifecycle.
    branch = git("branch", "--show-current").decode().strip()
    if not branch or branch == base:
        raise ValueError("open the PR from its own committed worktree branch")
    if git("status", "--porcelain").strip():
        raise ValueError("commit the intended patch changes before opening the PR")
    git("push", "--set-upstream", "origin", branch)
    return run("gh", "pr", "create", "--base", base, "--head", branch, "--title", title,
               "--body-file", str(body)).decode("utf-8").strip()


def read_blob(rev, name, limit=SIZE_LIMIT):
    ref = f"{rev}:{name}"
    if git("cat-file", "-t", ref).strip() != b"blob":
        raise ValueError(f"not a file in the submitted revision: {name}")
    if int(git("cat-file", "-s", ref)) > limit:
        raise ValueError(f"submitted file is too large: {name}")
    return git("show", ref)


def asset_path(plan_path, name):
    name = name.replace("\\", "/")
    path = PurePosixPath(name)
    if path.is_absolute() or ":" in name or ".." in path.parts:
        raise ValueError(f"asset paths must be portable and stay in the patch folder: {name}")
    joined = PurePosixPath(plan_path).parent / path
    if joined.parts[:2] != ("patches", "assets") or joined.suffix.lower() not in ASSET_TYPES:
        raise ValueError(f"only declared image or donor assets under patches/assets are imported: {name}")
    return str(joined)


def declared_assets(data, plan_path):
    for entry in data.get("changes", []):
        if entry["field"] == "picture":
            yield asset_path(plan_path, entry["after"]["file"])
    for entry in data.get("insertions", []):
        if "source" in entry:
            yield asset_path(plan_path, entry["source"])


def changed_plans(head, base, directory):
    """Read only JSON declarations and the assets they reference from a pinned ref."""
    fork = git("merge-base", base, head).decode().strip()
    changed = git("diff", "--name-only", "--diff-filter=AM", "-z", fork, head, "--", "patches/")
    documents = []
    for raw_name in changed.decode("utf-8").split("\0"):
        name = PurePosixPath(raw_name)
        if len(name.parts) != 2 or name.parts[0] != "patches" or name.suffix.lower() != ".json":
            continue
        if not SAFE_NAME.fullmatch(name.stem):
            raise ValueError(f"invalid patch file name: {name}")
        raw = read_blob(head, str(name), 512_000)
        data = json.loads(raw)
        if not isinstance(data, dict):
            raise ValueError(f"invalid patch: {name}")
        for asset in set(declared_assets(data, str(name))):
            # Avoid accepting paths whose characters have special meaning on Windows.
            if any(not SAFE_ASSET.fullmatch(part) or RESERVED.fullmatch(part.split(".")[0])
                   or part.endswith(".") for part in PurePosixPath(asset).parts):
                raise ValueError(f"nonportable asset name: {asset}")
            target = directory / asset
            target.parent.mkdir(parents=True, exist_ok=True)
            target.write_bytes(read_blob(head, asset))
        dest = directory / str(name)
        dest.parent.mkdir(parents=True, exist_ok=True)
        for entry in data.get("changes", []):
            if entry["field"] == "picture":
                entry["after"]["file"] = entry["after"]["file"].replace("\\", "/")
        for entry in data.get("insertions", []):
            if "source" in entry:
                entry["source"] = entry["source"].replace("\\", "/")
        dest.write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
        documents.append((f"{head[:10]}:{name}", load(dest)))
    if not documents:
        raise ValueError(f"no new or modified patches/*.json in {head[:12]}")
    return documents


def review(deck, base, refs, prs, remote, out):
    if prs and not SAFE_NAME.fullmatch(remote):
        raise ValueError("invalid Git remote name")
    base = revision(base)
    heads = [revision(ref) for ref in refs]
    for number in prs:
        if number <= 0:
            raise ValueError("PR number must be positive")
        # No checkout, no project commands from the PR are executed.
        git("fetch", "--no-tags", remote, f"refs/pull/{number}/head")
        heads.append(revision("FETCH_HEAD"))
    if not heads:
        raise ValueError("provide at least one --ref or --pr")
    sources = []
    review_dir = out.parent / f".{out.stem}.review-assets"
    review_dir.mkdir(parents=True, exist_ok=True)
    for head in dict.fromkeys(heads):
        # Unique fresh extraction directory protects against pre-existing symlinks.
        staged = Path(mkdtemp(prefix=head[:10] + "-", dir=review_dir))
        sources.extend(changed_plans(head, base, staged))
    joined = merge(scan(deck), sources)
    write(out, joined)
    return {"out": str(out), "reviewed_heads": list(dict.fromkeys(heads)),
            "changes": len(joined["changes"]), "insertions": len(joined["insertions"]),
            "deck_sha256": hashlib.sha256(deck.read_bytes()).hexdigest()}


def main():
    p = argparse.ArgumentParser(description=__doc__)
    modes = p.add_subparsers(dest="cmd", required=True)
    start = modes.add_parser("start")
    start.add_argument("name")
    start.add_argument("--base", default="HEAD")
    start.add_argument("--deck", type=Path)
    pr = modes.add_parser("pr")
    pr.add_argument("--base", default="main")
    pr.add_argument("--title", required=True)
    pr.add_argument("--body-file", type=Path, required=True)
    r = modes.add_parser("review")
    r.add_argument("--deck", required=True, type=Path)
    r.add_argument("--base", default="origin/main")
    r.add_argument("--ref", action="append", default=[])
    r.add_argument("--pr", action="append", type=int, default=[])
    r.add_argument("--remote", default="origin")
    r.add_argument("--out", required=True, type=Path)
    args = p.parse_args()
    try:
        if args.cmd == "start":
            print(workspace(args.name, args.base, args.deck))
        elif args.cmd == "pr":
            print(open_pr(args.base, args.title, args.body_file))
        else:
            if args.out.suffix.lower() != ".json":
                raise ValueError("review output must be a JSON file")
            print(json.dumps(review(args.deck.resolve(), args.base, args.ref, args.pr,
                                    args.remote, args.out.resolve()), ensure_ascii=False, indent=2))
    except (OSError, ValueError, KeyError, TypeError, AttributeError, BadZipFile) as exc:
        print(f"acadeck git: {exc}", file=sys.stderr)
        return 2
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
