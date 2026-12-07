#!/usr/bin/env python
"""Learn from a Bilibili video by looking at its slides, not its metadata.

Why this exists
---------------
Judging a tutorial by play count is a bad proxy: on Bilibili the highest-view
"tutorials" are often 30-second template ads, while the genuinely useful ones
(such as a recorded lecture on scientific presentations) sit at a fraction of
that. If the goal is to learn layout technique, the frames are the evidence.

Pipeline::

    yt-dlp (a section) -> cv2 scene-detect -> distinct frames -> contact sheet

Audio is deliberately ignored: slide composition is the thing being learned.

Requires: yt-dlp, opencv-python, and an ffmpeg binary. If ffmpeg is not on PATH,
``--ffmpeg`` can point at any copy (``imageio_ffmpeg.get_ffmpeg_exe()`` works).

Usage
-----
    python learn_from_video.py BV1N34y1D7vX --section 00:00:00-00:04:00
    python learn_from_video.py BV... --from 00:02:00 --minutes 6 --max-frames 16

Exit codes: 0 ok, 1 nothing extracted, 2 missing tool.
"""
from __future__ import annotations

import argparse
import shutil
import subprocess
import sys
from pathlib import Path


def _force_utf8_stdout() -> None:
    for stream in (sys.stdout, sys.stderr):
        enc = (getattr(stream, "encoding", "") or "").lower().replace("-", "")
        if enc != "utf8":
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")  # type: ignore[union-attr]
            except (AttributeError, ValueError):
                pass


def ensure_ffmpeg(explicit: str | None) -> str | None:
    """Return a directory that contains ffmpeg[.exe] for yt-dlp, or None."""
    if explicit:
        p = Path(explicit)
        return str(p.parent if p.is_file() else p)
    if shutil.which("ffmpeg"):
        return None           # already on PATH
    try:                      # imageio-ffmpeg ships a renamed binary
        import imageio_ffmpeg
        exe = Path(imageio_ffmpeg.get_ffmpeg_exe())
        local = Path.cwd() / ".ffbin"
        local.mkdir(exist_ok=True)
        target = local / ("ffmpeg.exe" if exe.suffix.lower() == ".exe" else "ffmpeg")
        if not target.exists():
            shutil.copyfile(exe, target)
            target.chmod(0o755)
        return str(local)
    except Exception:         # noqa: BLE001
        return None


def download(bvid: str, out: Path, section: str | None, ffdir: str | None,
             height: int = 480, part: int | None = None) -> Path | None:
    if not shutil.which("yt-dlp"):
        print("ERROR: yt-dlp not on PATH (pip install yt-dlp)", file=sys.stderr)
        return None
    out.parent.mkdir(parents=True, exist_ok=True)

    # Format selectors are not portable across bilibili uploads: older videos
    # may top out at 360p or need a login for the higher streams, and a fixed
    # "<=480p" selector then fails with "Requested format is not available".
    # Try progressively looser selectors instead of giving up.
    selectors = [
        f"bv*[height<={height}]/b[height<={height}]",
        f"b[height<={height}]",
        "bv*+ba/b",
        "b",
    ]
    last_err = ""
    for sel in selectors:
        cmd = ["yt-dlp", "--no-warnings", "-q", "-f", sel,
               "-o", str(out.with_suffix(".%(ext)s"))]
        if ffdir:
            cmd += ["--ffmpeg-location", ffdir]
        if section:
            cmd += ["--download-sections", f"*{section}"]
        url = f"https://www.bilibili.com/video/{bvid}"
        if part:
            # multi-part uploads: without ?p=N yt-dlp only ever fetches P1, which
            # silently yields a section that does not exist ("kept 1 frames")
            url += f"?p={part}"
        cmd.append(url)
        print(f"downloading (format {sel}):", " ".join(cmd))
        proc = subprocess.run(cmd, capture_output=True, text=True,
                              encoding="utf-8", errors="replace")
        if proc.returncode == 0:
            break
        last_err = (proc.stderr or "").strip()[-300:]
        if "Requested format is not available" not in last_err:
            break
    else:
        sel = None
    if proc.returncode != 0:
        print(last_err, file=sys.stderr)
        return None
    for cand in sorted(out.parent.glob(out.stem + ".*")):
        if cand.suffix.lower() in (".mp4", ".mkv", ".webm", ".flv"):
            return cand
    return None


def extract(video: Path, frames_dir: Path, threshold: float, max_frames: int,
            every_sec: float) -> list[tuple[float, Path]]:
    import cv2
    import numpy as np

    frames_dir.mkdir(parents=True, exist_ok=True)
    cap = cv2.VideoCapture(str(video))
    if not cap.isOpened():
        print(f"ERROR: cannot open {video}", file=sys.stderr)
        return []
    fps = cap.get(cv2.CAP_PROP_FPS) or 15.0
    total = int(cap.get(cv2.CAP_PROP_FRAME_COUNT))
    step = max(1, int(fps * max(every_sec, 0.5)))
    print(f"{video.name}: {total / fps:.0f}s @ {fps:.1f}fps, sampling every {step / fps:.0f}s")

    kept: list[tuple[float, Path]] = []
    prev = None
    for i in range(0, total, step):
        cap.set(cv2.CAP_PROP_POS_FRAMES, i)
        ok, frame = cap.read()
        if not ok:
            break
        grey = cv2.resize(cv2.cvtColor(frame, cv2.COLOR_BGR2GRAY), (160, 90))
        if prev is None or float(np.mean(cv2.absdiff(grey, prev))) > threshold:
            t = i / fps
            path = frames_dir / f"f{len(kept):02d}_{int(t):04d}s.png"
            cv2.imwrite(str(path), frame)
            kept.append((t, path))
            prev = grey
            if len(kept) >= max_frames:
                break
    cap.release()
    return kept


def contact_sheet(kept: list[tuple[float, Path]], out: Path, cols: int = 4) -> Path | None:
    """One image holding every kept frame -- cheap to read in a single look."""
    try:
        import cv2
        import numpy as np
    except ImportError:
        return None
    if not kept:
        return None
    tiles = [cv2.imread(str(p)) for _t, p in kept]
    tiles = [t for t in tiles if t is not None]
    if not tiles:
        return None
    h, w = tiles[0].shape[:2]
    rows = (len(tiles) + cols - 1) // cols
    sheet = np.full((rows * h, cols * w, 3), 255, dtype=np.uint8)
    for i, t in enumerate(tiles):
        r, c = divmod(i, cols)
        sheet[r * h:(r + 1) * h, c * w:(c + 1) * w] = cv2.resize(t, (w, h))
    cv2.imwrite(str(out), sheet)
    return out


def main(argv: list[str] | None = None) -> int:
    _force_utf8_stdout()
    ap = argparse.ArgumentParser(description="Extract distinct slide frames from a talk.")
    ap.add_argument("bvid", help="bilibili BV id, e.g. BV1N34y1D7vX")
    ap.add_argument("--section", help="yt-dlp section, e.g. 00:00:00-00:04:00")
    ap.add_argument("--from", dest="start", default=None, help="start time HH:MM:SS")
    ap.add_argument("--minutes", type=float, default=4.0)
    ap.add_argument("--out", default=".recon/vid", help="working directory")
    ap.add_argument("--max-frames", type=int, default=20)
    ap.add_argument("--threshold", type=float, default=8.0,
                    help="scene-change threshold on an 8-bit grey diff (lower = more frames)")
    ap.add_argument("--every-sec", type=float, default=1.0)
    ap.add_argument("--ffmpeg", default=None, help="path to an ffmpeg binary or its dir")
    ap.add_argument("--part", type=int, default=None,
                    help="多 P 视频的分 P 序号（不加则只下载 P1）")
    ap.add_argument("--reuse", action="store_true", help="skip download if a file exists")
    args = ap.parse_args(argv)

    out_dir = Path(args.out) / args.bvid
    ffdir = ensure_ffmpeg(args.ffmpeg)
    if ffdir is None and not shutil.which("ffmpeg"):
        print("WARN: no ffmpeg found; section downloads will fail. "
              "Install ffmpeg or `pip install imageio-ffmpeg`.", file=sys.stderr)

    section = args.section
    if section is None and args.start:
        hh, mm, ss = (args.start.split(":") + ["0", "0"])[:3]
        start = int(hh) * 3600 + int(mm) * 60 + int(ss)
        end = start + int(args.minutes * 60)
        fmt = lambda s: f"{s // 3600:02d}:{(s % 3600) // 60:02d}:{s % 60:02d}"
        section = f"{fmt(start)}-{fmt(end)}"

    video = next((p for p in out_dir.glob("*.mp4")), None) if args.reuse else None
    if video is None:
        video = download(args.bvid, out_dir / "download", section, ffdir,
                         part=getattr(args, "part", None))
    if video is None:
        print("ERROR: download failed", file=sys.stderr)
        return 1
    print(f"video: {video}  ({video.stat().st_size / 1e6:.1f} MB)")

    kept = extract(video, out_dir / "frames", args.threshold,
                   args.max_frames, args.every_sec)
    if not kept:
        print("ERROR: no frames extracted", file=sys.stderr)
        return 1
    print(f"kept {len(kept)} frames in {out_dir / 'frames'}")
    for t, p in kept[:24]:
        print(f"  {t:7.1f}s  {p.name}")

    sheet = contact_sheet(kept, out_dir / "contact_sheet.png")
    if sheet:
        print(f"contact sheet: {sheet}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
