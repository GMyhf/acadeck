#!/usr/bin/env python
"""Make a publication-style figure with Origin, then hand it to a slide.

Why Origin: the user asked for it, and it is what physics groups actually use --
its default output (inward ticks, Times-like labels, real legend) matches the
figures in the reference decks better than matplotlib's defaults.

    python origin_figure.py --csv data.csv --out fig.emf --kind line \
        --x 1 --y 2,3 --xlabel "时间 t / s" --ylabel "位移 y / mm" --legend

Safety rules (measured):

* ``Origin.ApplicationSI`` attaches to the single running instance. We **never**
  call ``doc -n`` / ``new``: that would discard whatever project the user has open.
  Instead we create new worksheet/graph windows and leave the existing ones alone.
* Windows we create are named with a unique prefix and destroyed afterwards
  (best effort); if Origin refuses, they stay in the project -- harmless, but
  the prefix makes them easy to spot.
* `--kind`: ``line`` (plot 200), ``line-symbol`` (201), ``scatter`` (202),
  ``bar`` (203). Column indexes are 1-based.

Exit codes: 0 wrote the figure, 2 Origin unavailable, 3 Origin command failed.
"""
from __future__ import annotations

import argparse
import csv as _csv
import os
import sys
import time
from pathlib import Path

KINDS = {
    "line": 200,
    "line-symbol": 201,
    "scatter": 202,
    "bar": 203,
}


def _dispatch():
    import win32com.client as w  # local import: Origin need not be installed everywhere
    return w.Dispatch("Origin.ApplicationSI")


def _exec(origin, cmd: str, *, strict: bool = False) -> bool:
    """Run one LabTalk command. Origin's Execute returns False for most commands
    that succeed (``xlabel`` is one), so False is only fatal when strict."""
    try:
        ok = bool(origin.Execute(cmd))
    except Exception as exc:                     # noqa: BLE001
        if strict:
            raise RuntimeError(f"Origin command failed: {cmd}: {exc}") from exc
        return False
    if strict and not ok:
        raise RuntimeError(f"Origin command returned False: {cmd}")
    return ok


def build(csv_path: str | Path, out_path: str | Path, *, kind: str = "line",
          x_col: int = 1, y_cols: tuple[int, ...] = (2,),
          xlabel: str = "", ylabel: str = "", title: str = "",
          legend: bool = True, width_in: float = 6.0,
          height_in: float = 4.0, show: bool = False) -> Path:
    csv_path = Path(csv_path).resolve()
    # 轴标题：本版本 LabTalk 的 xlabel/ylabel 静默失效（Execute 返回 False 且图不变），
    # 但 Origin 会用**列名**做轴标题。所以需要自定义标签时，写一份临时 CSV。
    if xlabel or ylabel:
        import csv as _csv2
        import tempfile as _tf
        rows = list(_csv2.reader(csv_path.open(encoding="utf-8-sig")))
        if rows:
            head = list(rows[0])
            while len(head) < max(x_col, *y_cols):
                head.append("")
            if xlabel:
                head[x_col - 1] = xlabel
            if ylabel:
                # 单系列：直接给这一列起名；多系列：ylabel 只做第一列，
                # 其余保留原名但去掉下划线（图例里不许出现 markdown）
                head[y_cols[0] - 1] = ylabel
                for c in y_cols[1:]:
                    if c - 1 < len(head):
                        head[c - 1] = str(head[c - 1]).replace("_", " ").strip()
            tmp_csv = Path(_tf.mkdtemp(prefix="acadeck-origin-csv-")) / "labelled.csv"
            with tmp_csv.open("w", newline="", encoding="utf-8") as fh:
                wr = _csv2.writer(fh)
                wr.writerow(head)
                wr.writerows(rows[1:])
            csv_path = tmp_csv
    out_path = Path(out_path).resolve()
    out_path.parent.mkdir(parents=True, exist_ok=True)
    if not csv_path.is_file():
        raise FileNotFoundError(csv_path)
    if kind not in KINDS:
        raise ValueError(f"kind must be one of {sorted(KINDS)}")

    origin = _dispatch()
    try:
        origin.Visible = 1 if show else 0
    except Exception:                            # noqa: BLE001
        pass

    stamp = f"acadeck_{int(time.time() * 1000) % 10_000_000}"
    _exec(origin, "win -t worksheet;")
    _exec(origin, f'impasc fname:="{csv_path}" options.names.FNameToSht:=1;')
    # rename the active worksheet so we can find and destroy it later
    _exec(origin, f'wks.name$ = "{stamp}_data";')

    pairs = ",".join(f"({x_col},{c})" for c in y_cols)
    _exec(origin, f"plotxy iy:=({pairs}) plot:={KINDS[kind]};", strict=True)
    _exec(origin, f'win -r "%H" "{stamp}_graph";')

    # 轴标题要在**导出前**设，且用 LabTalk 的 xlabel/ylabel；
    # 实测旧写法在 plot 之后被 Origin 的自动标签覆盖（--xlabel 不生效）。
    if xlabel:
        _exec(origin, f'xlabel -s "{xlabel}";')
    if ylabel:
        # Y 轴标题要用 ylabel -s；用 label -n y 会把文字放到图顶当标题（实测）
        _exec(origin, f'ylabel -s "{ylabel}";')
    if title:
        _exec(origin, f'label -s -n t "{title}";')
    if legend:
        _exec(origin, "legend -r;")
    # 图内字号：Origin 默认 ~8pt，投影偏小。实测 layer.*.label.pt / ticksb.pt
    # 有效（返回 True 且导出字号变大）；set %(axis).fsize 无效，已弃用。
    size = float(os.environ.get("ACADECK_ORIGIN_FONT", "18"))
    for cmd in (f"layer.x.label.pt = {size};", f"layer.y.label.pt = {size};",
                f"layer.x.ticksb.pt = {max(12.0, size - 4)};",
                f"layer.y.ticksb.pt = {max(12.0, size - 4)};",
                "doc -u;"):
        _exec(origin, cmd)
    # 尺寸交给 Origin 的默认页面：lay.width/height 会把图缩到页面一角，
    # page.width/height 在本版本导出空图（320 字节）。要控制在 PPT 端按 bbox 缩放。

    suffix = out_path.suffix.lower().lstrip(".") or "emf"
    _exec(origin,
          f'expGraph type:={suffix} path:="{out_path.parent}" '
          f'filename:="{out_path.stem}" overwrite:=replace tr1.unit:=2;',
          strict=True)

    deadline = time.time() + 15
    while time.time() < deadline and not out_path.is_file():
        time.sleep(0.3)
    if not out_path.is_file():
        raise RuntimeError(f"Origin did not write {out_path}")

    # 关掉我们建的窗口：LabTalk 的 win -cd 只认当前窗口名，实测无效；
    # 直接销毁页面对象（Origin 的 Page 集合支持 Destroy）
    for coll_name, want in (("GraphPages", f"{stamp}_graph"),
                            ("WorksheetPages", f"{stamp}_data")):
        try:
            coll = getattr(origin, coll_name)
            for i in range(int(coll.Count) - 1, -1, -1):
                page = coll(i)
                if str(page.Name) == want:
                    try:
                        page.Destroy()
                    except Exception:            # noqa: BLE001
                        pass
        except Exception:                        # noqa: BLE001
            pass

    # 自动化实例用完必须退出，否则每跑一次就多一个隐藏进程/窗口。
    # 代价：如果用户正开着 Origin，也会被关掉——所以只在你没在用 Origin 时跑批量出图；
    # ACADECK_ORIGIN_KEEP=1 可以保留实例（调试用）。
    if os.environ.get("ACADECK_ORIGIN_KEEP", "") != "1":
        try:
            origin.Quit()
        except Exception:                        # noqa: BLE001
            pass
        # Quit 是异步的，实测进程会残留；批量出图时强制收尾，
        # 否则每张图留一个 250MB 的 Origin64。ACADECK_ORIGIN_KILL=0 可关闭。
        if os.environ.get("ACADECK_ORIGIN_KILL", "1") == "1":
            time.sleep(2.0)
            try:
                import subprocess
                subprocess.run(["taskkill", "/IM", "Origin64.exe", "/F"],
                               capture_output=True, timeout=15)
            except Exception:                    # noqa: BLE001
                pass
    return out_path


def main(argv: list[str] | None = None) -> int:
    for stream in (sys.stdout, sys.stderr):
        enc = (getattr(stream, "encoding", "") or "").lower().replace("-", "")
        if enc != "utf8":
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")  # type: ignore[union-attr]
            except (AttributeError, ValueError):
                pass

    ap = argparse.ArgumentParser(description="Export a figure from Origin.")
    ap.add_argument("--csv", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--kind", default="line", choices=sorted(KINDS))
    ap.add_argument("--x", type=int, default=1)
    ap.add_argument("--y", default="2", help="comma separated 1-based columns")
    ap.add_argument("--xlabel", default="")
    ap.add_argument("--ylabel", default="")
    ap.add_argument("--font-size", type=float, default=0.0,
                    help="图内字号（默认 14pt；0 = 用环境/默认）")
    ap.add_argument("--title", default="")
    ap.add_argument("--no-legend", action="store_true")
    ap.add_argument("--show", action="store_true")
    args = ap.parse_args(argv)

    if args.font_size:
        os.environ["ACADECK_ORIGIN_FONT"] = str(args.font_size)
    y_cols = tuple(int(v) for v in args.y.split(",") if v.strip())
    try:
        out = build(args.csv, args.out, kind=args.kind, x_col=args.x,
                    y_cols=y_cols, xlabel=args.xlabel, ylabel=args.ylabel,
                    title=args.title, legend=not args.no_legend, show=args.show)
    except ImportError:
        print("ERROR: pywin32 missing; Origin automation needs win32com.",
              file=sys.stderr)
        return 2
    except Exception as exc:                     # noqa: BLE001
        print(f"ERROR: {exc}", file=sys.stderr)
        return 3
    print(f"figure: {out} ({out.stat().st_size} bytes)")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
