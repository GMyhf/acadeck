#!/usr/bin/env python
"""Packaged operations: the verbs an agent calls instead of hand-placing shapes.

Why this file exists
--------------------
Teaching an agent "how to draw a callout" by describing it in prose means the
agent has to re-derive 6 COM calls every time, and small differences creep in.
Video tutorials are also written in *operations* ("put the picture inside the
shape", "give this line a red outline"), not in individual COM calls.

So each entry here is one **operation**, with:

* a stable name and signature,
* the naming convention already applied (`!!k-`, `#sN-`, `-cap` …),
* defaults taken from the design system,
* a one-line docstring written as a *trigger* ("when the page needs X, call this").

`operations.json` is the machine-readable catalogue; `references/20-operations.md`
is the same thing written for a reader. `python ops.py --list` prints it, so an
agent that only knows `ops.py` exists can discover the rest.

Nothing here replaces `ppt_driver`; every function is a thin composition on top.
"""
from __future__ import annotations

import json
import os
import sys
from pathlib import Path
from typing import Any, Iterable, Optional, Sequence

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))

EMU_PT = 12700


def _ole(rgb: int) -> int:
    """RGB -> OLE (BGR). PowerPoint's ``ForeColor.RGB`` is byte-swapped."""
    r, g, b = (rgb >> 16) & 0xFF, (rgb >> 8) & 0xFF, rgb & 0xFF
    return (b << 16) | (g << 8) | r


def _shape(drv, slide, kind: int, x, y, w, h, name: str,
           fill: Optional[int] = None, line: Optional[int] = None,
           line_visible: bool = True):
    shp = drv.add_shape(
        slide, kind, x, y, w, h,
        fill_rgb=_ole(fill) if fill is not None else None,
        line_rgb=_ole(line) if line is not None else None,
        line_visible=line_visible,
    )
    shp.Name = name
    return shp


def _text(drv, slide, name: str, x, y, w, h, text: str, *,
          size: float, rgb: int, bold: bool = False,
          cn: str = "微软雅黑", en: str = "Arial", align: int = 1):
    box = drv.add_textbox(slide, x, y, w, h, text=text, size=size,
                          cn_font=cn, en_font=en, rgb=_ole(rgb),
                          bold=bold, autofit=False)
    box.Name = name
    try:
        box.TextFrame.TextRange.ParagraphFormat.Alignment = align
        box.TextFrame.VerticalAnchor = 3          # middle
    except Exception:                             # noqa: BLE001
        pass
    return box


# --------------------------------------------------------------------------- #
# operations
# --------------------------------------------------------------------------- #
def picture_in_shape(drv, slide, name: str, bbox: Sequence[float], image: str, *,
                     kind: int = 9, line: Optional[int] = None,
                     weight: float = 0.0) -> Any:
    """Use when a photo/diagram must travel with the layout (Morph, zoom).

    The image becomes the *fill* of a shape, so renaming and repositioning the
    container on the next page carries the picture with it. A standalone picture
    has no container and can only fade in/out.
    """
    import os
    x, y, w, h = bbox
    shp = _shape(drv, slide, kind, x, y, w, h, name,
                 fill=None, line=line, line_visible=bool(line))
    shp.Fill.UserPicture(os.path.abspath(image))
    if weight:
        shp.Line.Weight = weight
    return shp


def callout(drv, slide, name: str, anchor: Sequence[float], text: str, *,
            text_xy: Sequence[float], size: float = 13.0,
            rgb: int = 0x5C5C5C, leader_rgb: Optional[int] = None,
            cn: str = "微软雅黑", en: str = "Arial") -> dict:
    """Use when a label must point at a specific part of a figure.

    Draws a leader line plus a label; the label name gets ``-cap`` so the size
    checks treat it as fine print instead of body copy.
    """
    ax, ay = anchor
    tx, ty = text_xy
    leader_rgb = leader_rgb if leader_rgb is not None else rgb
    line = slide.Shapes.AddLine(ax, ay, tx, ty)
    line.Line.ForeColor.RGB = _ole(leader_rgb)
    line.Line.Weight = 1.0
    line.Name = f"{name}-leader"
    label = _text(drv, slide, f"{name}-cap", tx, ty - 11, 220, 22, text,
                  size=size, rgb=rgb, cn=cn, en=en)
    return {"leader": line, "label": label}


def three_line_table(drv, slide, name: str, bbox: Sequence[float],
                     data: Sequence[Sequence[str]], **kwargs) -> Any:
    """Use for any multi-row table, especially with merged cells or >5 rows."""
    x, y, w, h = bbox
    return drv.add_table(slide, list(data), x, y, w, h, name=name, **kwargs)


def kpi_row(drv, slide, name: str, bbox: Sequence[float],
            items: Iterable[tuple[str, str, str]], *,
            accent: int = 0x2F6B4F, ink: int = 0x1B1B1B,
            muted: int = 0x5C5C5C, cn: str = "微软雅黑", en: str = "Arial") -> list:
    """Use for 2–3 headline numbers; each gets big value, label and unit.

    The unit line is the one that has to answer "so what" -- never restate the
    number there.
    """
    x, y, w, h = bbox
    items = list(items)
    if not items:
        return []
    col = w / len(items)
    out = []
    for i, (value, label, unit) in enumerate(items):
        cx = x + i * col
        out.append(_text(drv, slide, f"{name}-{i}", cx, y, col - 8, h * 0.55,
                         value, size=h * 0.30, rgb=accent, bold=True, cn=cn, en=en))
        out.append(_text(drv, slide, f"{name}-{i}-label", cx, y + h * 0.58,
                         col - 8, h * 0.20, label, size=18, rgb=ink, cn=cn, en=en))
        out.append(_text(drv, slide, f"{name}-{i}-unit", cx, y + h * 0.80,
                         col - 8, h * 0.18, unit, size=13, rgb=muted, cn=cn, en=en))
    return out


def legend(drv, slide, name: str, bbox: Sequence[float],
           items: Iterable[tuple[str, str]], *, ink: int = 0x1B1B1B,
           muted: int = 0x5C5C5C, gap: float = 58.0,
           cn: str = "微软雅黑", en: str = "Arial") -> list:
    """Use when a figure has more than ~4 labelled parts.

    A legend column beats label lines crossing the artwork: leaders that cut
    through a diagram make it unreadable, and that is exactly what happened when
    the apparatus page was first drawn by hand.
    """
    x, y, w, _h = bbox
    out = []
    cy = y
    for i, (head, body) in enumerate(items):
        out.append(_text(drv, slide, f"{name}-{i}", x, cy, w, 22, head,
                         size=14, rgb=ink, bold=True, cn=cn, en=en))
        out.append(_text(drv, slide, f"{name}-{i}-cap", x, cy + 22, w, 22, body,
                         size=12, rgb=muted, cn=cn, en=en))
        cy += gap
    return out


def image_strip(drv, slide, name: str, bbox: Sequence[float],
                images: Sequence[str], *, active: int = 0,
                gap: float = 6.0, lift: float = 18.0,
                radius: int = 5) -> dict:
    """Use for a film-strip / carousel of images where one is "current".

    Measured technique (tutorial: 同事的PPT卷翻全场): lay the images out in a
    column, then place a **copy of the current one on top, slightly offset and
    lifted** -- on the next page the strip shifts by one step and a different
    image becomes current, so Morph reads it as scrolling rather than cutting.

    Domain fit: high for portfolios/product decks, **low for academic reports**
    (a set of results is usually better as small multiples than as a carousel).
    """
    x, y, w, h = bbox
    images = list(images)
    if not images:
        return {}
    n = len(images)
    cell = (h - gap * (n - 1)) / n
    made = []
    for i, img in enumerate(images):
        shp = _shape(drv, slide, radius, x, y + i * (cell + gap), w, cell,
                     f"{name}-{i}", fill=None, line=0xD9D9D9)
        shp.Fill.UserPicture(os.path.abspath(img))
        made.append(shp)
    active = max(0, min(active, n - 1))
    top = _shape(drv, slide, radius, x + w * 0.06,
                 y + active * (cell + gap) - lift, w, cell,
                 f"{name}-current", fill=None, line=0x2F6B4F)
    top.Fill.UserPicture(os.path.abspath(images[active]))
    try:
        top.Line.Weight = 2.0
        top.ZOrder(0)                     # msoBringToFront
    except Exception:                     # noqa: BLE001
        pass
    return {"strip": made, "current": top, "cell": cell}


def bar_row(drv, slide, name: str, bbox: Sequence[float],
            values: Sequence[tuple[str, float, float]], *,
            fill: int = 0x2F6B4F, axis_tone: int = 0xD9D9D9,
            label_rgb: int = 0x5C5C5C, cn: str = "微软雅黑",
            en: str = "Arial", bar_frac: float = 0.45,
            show_values: bool = True, value_fmt: str = "{:.3g}",
            label_size: float = 12.0,
            cn_font: Optional[str] = None, en_font: Optional[str] = None) -> dict:
    # 参数名不统一会直接报 TypeError（实测同一份构建里两种写法混用）。
    # 这里接受 three_line_table 的 cn_font/en_font 作为别名。
    """Use for a small bar chart built from shapes (not a chart object).

    ``values`` is ``[(label, value, scale_max), ...]``. Shapes are used because
    each bar must be animated on its own (see :func:`reveal_bars`) and because a
    native chart object's default styling fights the design system.

    Returns ``{"bars": [...], "axis": shape, "labels": [...]}``.
    """
    cn = cn_font or cn
    en = en_font or en
    x, y, w, h = bbox
    values = list(values)
    if not values:
        return {"bars": [], "axis": None, "labels": []}
    n = len(values)
    slot = w / n
    bar_w = slot * max(0.2, min(0.8, bar_frac))
    axis = _shape(drv, slide, 1, x, y + h, w, 1.5, f"{name}-axis",
                  fill=axis_tone, line_visible=False)
    bars, labels = [], []
    for i, (label, value, vmax) in enumerate(values):
        frac = 0.0 if vmax <= 0 else max(0.0, min(1.0, value / vmax))
        bh = max(h * frac, 1.0)
        bx = x + i * slot + (slot - bar_w) / 2
        bar = _shape(drv, slide, 1, bx, y + h - bh, bar_w, bh,
                     f"{name}-bar-{i}", fill=fill, line_visible=False)
        bars.append(bar)
        if show_values:
            # f"{v:g}" leaks full float precision for values like 0.0474362 and
            # the label then wraps onto two lines. Default to 3 significant
            # digits; callers with exact integers can pass value_fmt="{:.0f}".
            try:
                shown = value_fmt.format(value)
            except (ValueError, IndexError):
                shown = f"{value:g}"
            labels.append(_text(drv, slide, f"{name}-val-{i}-cap",
                                bx - 6, y + h - bh - 20, bar_w + 12, 18, shown,
                                size=label_size, rgb=label_rgb, cn=cn, en=en,
                                align=2))
        labels.append(_text(drv, slide, f"{name}-label-{i}-cap",
                            bx - slot * 0.05, y + h + 6, slot * 0.95, 20,
                            label, size=12, rgb=label_rgb, cn=cn, en=en, align=2))
    return {"bars": bars, "axis": axis, "labels": labels}


def reveal_bars(drv, slide, bars: Sequence, *, duration: float = 0.4,
                effect: int = 22) -> list:
    """Use to make bars grow out of the baseline, one after another.

    ``effect=22`` is ``msoAnimEffectWipe`` and the direction is a separate
    parameter; measured mapping on this build is 1=up, 2=right, 3=down, 4=left.
    ``wipe(up)`` is exactly how a bar grows from its base. Trigger 3 is
    "after previous", so the sequence plays without clicks.
    """
    made = []
    for bar in bars:
        made.append(drv.add_effect(slide, bar, effect, 3, duration, direction=1))
    return made


def reveal_list(drv, slide, textbox, *, effect: int = 10,
                duration: float = 0.3) -> Any:
    """Use for a bullet list that should appear one point at a time.

    Measured 2026-11-30: adding an entrance effect to a **multi-paragraph** text
    box already writes ``<p:bldP spid=.. grpId=..>``, i.e. PowerPoint builds it
    paragraph by paragraph by default -- no extra switch is needed. This helper
    exists to make that explicit, to set "after previous", and to refuse when
    the box has fewer than two paragraphs (then it is just a shape effect, and
    the caller should say so).
    """
    # Count paragraph breaks in the text rather than trusting
    # TextRange.Paragraphs().Count: late-bound COM returns a range there, and its
    # Count is not the paragraph count (measured: a 3-line box reported <2).
    try:
        raw = str(textbox.TextFrame.TextRange.Text)
        raw = raw.replace(chr(13) + chr(10), chr(13))
        n = raw.count(chr(13)) + raw.count(chr(10)) + 1
    except Exception:                        # noqa: BLE001
        n = 0
    if n < 2:
        raise ValueError(
            "reveal_list: the text box has fewer than 2 paragraphs, so there is "
            "nothing to reveal one by one; use add_effect directly")
    return drv.add_effect(slide, textbox, effect, 3, duration)


def origin_figure(drv, slide, name: str, bbox: Sequence[float],
                  csv_path: str, *, kind: str = "line", x_col: int = 1,
                  y_cols: Sequence[int] = (2,), xlabel: str = "",
                  ylabel: str = "", title: str = "",
                  workdir: Optional[str] = None) -> Any:
    """Origin 出图并插入页面（EMF 矢量，缩放不糊）。

    没有 Origin 或自动化失败时抛 RuntimeError，由调用方退回 matplotlib。
    """
    import tempfile
    from pathlib import Path as _P
    import origin_figure as _of

    out_dir = _P(workdir) if workdir else _P(tempfile.mkdtemp(prefix="acadeck-origin-"))
    emf = out_dir / f"{name.replace('#', '').replace('-', '_') or 'fig'}.emf"
    _of.build(csv_path, emf, kind=kind, x_col=x_col, y_cols=tuple(y_cols),
              xlabel=xlabel, ylabel=ylabel, title=title)
    x, y, w, h = bbox
    pic = drv.add_picture(slide, str(emf), x, y, w, h)
    pic.Name = name
    # 缩放守门：Origin 默认页面宽约 432pt。缩到 60% 以下时，轴线在投影上会变发丝
    # （用户实测反馈）。这里只提示，不改用户给定的盒子。
    scale = float(w) / 432.0
    if scale < 0.6:
        print(f"WARN origin_figure: {name} 缩放 {scale:.0%}（<60%）——"
              f"轴线会变细，建议放大盒子、或在 Origin 里加粗线条后重新导出")
    return pic


def emphasis_numbers(drv, slide, shape, *, digits_font: str = "Cambria",
                     size_factor: float = 1.12, bold: bool = True,
                     thin_space: bool = True) -> dict:
    """走一遍文本，把**数字与单位**和正文分开排（用户 2026-12-07 要求）。

    问题：数字与中文同字体同字重时"混成一团"、看起来平。
    做法（全在 COM 里，不改 XML）：
    - 数字段换**罗马/衬线数字字体**（默认 Cambria；Times New Roman 亦可）；
    - 数字段字号 ×1.12、加粗；单位与文字保持正文字体；
    - 数字与单位之间补**细空格**（U+2009），区间符号两侧不再挤在一起。
    返回 {"runs": 数字段数, "font": ...}。
    """
    import re
    tf = shape.TextFrame
    full = str(tf.TextRange.Text)
    if not full.strip():
        return {"runs": 0}
    tokens = re.split(r"([0-9]+(?:[.][0-9]+)?(?:\s*[–\-~]\s*[0-9]+(?:[.][0-9]+)?)?)",
                      full)
    tf.TextRange.Text = ""
    tr = tf.TextRange
    digits = 0
    for i, tok in enumerate(tokens):
        if not tok:
            continue
        is_num = bool(re.fullmatch(r"[0-9]+(?:[.][0-9]+)?(?:\s*[–\-~]\s*[0-9]+(?:[.][0-9]+)?)?", tok))
        text = tok
        if thin_space and is_num:
            text = text.replace(" ", " ")
        run = tr.InsertAfter(text)
        if is_num:
            digits += 1
            try:
                run.Font.Name = digits_font
                run.Font.NameFarEast = digits_font
            except Exception:                     # noqa: BLE001
                pass
            try:
                base = float(run.Font.Size)
                run.Font.Size = base * float(size_factor)
            except Exception:                     # noqa: BLE001
                pass
            if bold:
                try:
                    run.Font.Bold = -1
                except Exception:                 # noqa: BLE001
                    pass
    return {"runs": digits, "font": digits_font}


def strip_placeholders(drv, slide) -> int:
    """删掉本页没有文字的空占位符（它们会显示"单击此处添加标题"）。"""
    return drv.strip_empty_placeholders(slide)


def fit_text(drv, slide, **kwargs) -> int:
    """Use once per page after the text is final: shrink boxes to the text.

    超大的文本框会抢点击、拖乱邻居，是"人改不动"的主要来源。
    """
    return drv.fit_text(slide, **kwargs)


def deco_band(drv, slide, name: str, side: str = "left", *,
              width: float = 110.0, alpha: float = 12.0,
              rgb: int = 0x123A63, page: tuple[float, float] = (960.0, 540.0)) -> Any:
    """Edge band: a full-height translucent strip hugging one side.

    This is the one decoration the reference deck and the CUPT finals share --
    it gives the page a floor without competing with content. Keep alpha <= 15%.
    """
    w, h = page
    x = 0.0 if side == "left" else w - width
    shp = drv.add_shape(slide, 1, x, 0, width, h)         # 1 = rectangle
    shp.Name = name
    shp.Fill.Solid()
    shp.Fill.ForeColor.RGB = _ole(rgb)
    # PowerPoint 的 Fill.Transparency 用 0..1（不是 0..100）——传 88 会被拒
    shp.Fill.Transparency = max(0.0, min(1.0, 1.0 - float(alpha) / 100.0))
    shp.Line.Visible = 0
    try:
        shp.ZOrder(1)                         # 1 = send to back（Placement 只对占位符有效）
    except Exception:                         # noqa: BLE001
        pass
    return shp


def title_rule(drv, slide, name: str, x: float, y: float, *,
               width: float = 90.0, weight: float = 2.5,
               rgb: int = 0x123A63) -> Any:
    """Short rule next to/under a title -- pins the heading to the layout."""
    shp = slide.Shapes.AddLine(x, y, x + width, y)
    shp.Line.ForeColor.RGB = _ole(rgb)
    shp.Line.Weight = weight
    shp.Name = name
    return shp


def subtitle_block(drv, slide, name: str, x: float, y: float, *,
                   size: float = 10.0, rgb: int = 0x123A63) -> Any:
    """Small square at the subtitle's left edge: cheapest hierarchy cue there is."""
    shp = drv.add_shape(slide, 1, x, y, size, size)
    shp.Name = name
    shp.Fill.Solid()
    shp.Fill.ForeColor.RGB = _ole(rgb)
    shp.Line.Visible = 0
    return shp


def page_numbers(drv, slides: Sequence) -> int:
    """Use once per deck: turn on PowerPoint's own page-number field on every slide.

    Zero-context builds kept typing "07" into a text box. Typed numbers do not
    survive a page deletion, and `verify_deck --plan` flags them (11 warns on one
    real build). This walks the slides and enables the field, then returns how
    many it touched.
    """
    n = 0
    for sl in slides:
        try:
            drv.show_page_number(sl, True)
            n += 1
        except Exception:                    # noqa: BLE001
            continue
    return n


def reveal_chart(drv, slide, chart: dict, *, axis_duration: float = 0.4,
                 bar_duration: float = 0.45) -> dict:
    """Use for any data page: axes first, then the data grows.

    Tutorial footage and the user's own review both say the same thing -- a chart
    that appears complete reads as a picture, while "axis, then bars" reads as a
    measurement being taken. Order matters as much as the effect:

        1. baseline + axis_line fade in (after previous)
        2. each bar wipes up from the baseline (after previous)

    ``chart`` is the dict returned by :func:`bar_row`.
    """
    made = {"axis": [], "bars": []}
    axis = chart.get("axis")
    if axis is not None:
        made["axis"].append(drv.add_effect(slide, axis, 10, 3, axis_duration))
    for bar in chart.get("bars") or []:
        made["bars"].append(drv.add_effect(slide, bar, 22, 3, bar_duration,
                                           direction=1))
    return made


def pose(drv, slide, name: str, bbox: Sequence[float], *, kind: int = 9,
         rotation: float = 0.0, fill: Optional[int] = None,
         line: Optional[int] = None, weight: float = 2.0) -> Any:
    """Use to show a physical process (swing, rotation, deflection) via Morph.

    Put the same name on the previous page at another ``rotation``: Morph
    interpolates the angle, which is the only honest way to show a pendulum
    swinging or a disc turning without exporting a video.

    ``rotation`` is in degrees, clockwise (PowerPoint convention).
    """
    x, y, w, h = bbox
    shp = _shape(drv, slide, kind, x, y, w, h, name, fill=fill, line=line,
                 line_visible=line is not None)
    try:
        shp.Rotation = float(rotation)
        if weight:
            shp.Line.Weight = weight
    except Exception:                        # noqa: BLE001
        pass
    return shp


def equation(drv, slide, name: str, bbox: Sequence[float], latex: str, *,
             size: float = 22.0) -> Any:
    """原生公式（可编辑、可搜索），走真 Word 的公式对象 + 剪贴板。

    三条路按可靠性排序，函数内部自动退让：
    1. 真 Word 16 建式 → 剪贴板(MathML) → 粘进文本框  → 得到 `<m:oMath>`；
    2. `inject_omml`（写 XML）——只在需要批量注入时用；
    3. `ops.text_formula`（富文本真上下标）——处处能打开但不是公式对象。

    ⚠️ `Word.Application` 这个 ProgID 可能被 WPS 抢注（本机就是），
    所以只认真 Word：`word_equation.real_word()` 会校验可执行文件路径。
    """
    import word_equation as _we

    x, y, w, h = bbox
    box = drv.add_textbox(slide, x, y, w, h, text="", size=size,
                          cn_font="Cambria Math", en_font="Cambria Math",
                          autofit=False, name=name)
    try:
        word = _we.real_word()
        _we.build_and_copy(word, latex)
        if _we.paste_into(box):
            return box
    except Exception:                             # noqa: BLE001
        pass
    # 退路：富文本真上下标（至少上下标是对的）
    plain = _we.latex_to_linear(latex)
    parts = []
    for chunk in plain.split("_"):
        if parts:
            parts.append((chunk[:1], "sub"))
            parts.append((chunk[1:], ""))
        else:
            parts.append((chunk, ""))
    tr = box.TextFrame.TextRange
    tr.Text = ""
    for text, script in parts:
        if not text:
            continue
        run = tr.InsertAfter(text)
        if script == "sub":
            run.Font.Subscript = -1
    return box


def text_formula(drv, slide, name: str, bbox: Sequence[float],
                 parts: Sequence[tuple[str, str]], *, size: float = 24.0,
                 rgb: int = 0x101010, italic: bool = True,
                 cn: str = "微软雅黑", en: str = "Cambria Math") -> Any:
    """Use when native OMML cannot be trusted (older PowerPoint refuses a14:m).

    ``parts`` is ``[(text, script), ...]`` with ``script`` in ``"", "sub", "sup"``.
    Real subscripts/superscripts via COM (``Font.Subscript``), so ``T₀`` stops
    being two characters at the same baseline. Not searchable like OMML, but it
    opens everywhere.
    """
    x, y, w, h = bbox
    box = drv.add_textbox(slide, x, y, w, h, text="", size=size, cn_font=cn,
                          en_font=en, rgb=_ole(rgb), italic=italic,
                          autofit=False, name=name)
    tr = box.TextFrame.TextRange
    for text, script in parts:
        run = tr.InsertAfter(text)
        if script == "sub":
            run.Font.Subscript = -1        # msoTrue
        elif script == "sup":
            run.Font.Superscript = -1
    return box


def native_chart(drv, slide, name: str, bbox: Sequence[float], *,
                 kind: int = -4169, values: Sequence[float] = (),
                 categories: Sequence[Any] = (), legend: bool = False,
                 size: float = 12.0, series_rgb: Optional[int] = None):
    """原生图表，且**每加一张就关掉它的数据工作簿**——不关就只能建第一张。

    实测（2026-12-02，PowerPoint 自动化）：`Shapes.AddChart2` 在同一进程里
    **只有第一次成功**；从第二张起一律返回 ``0x80020009 DISP_E_EXCEPTION``。
    原因不是参数，而是第一张图的数据工作簿（"Microsoft PowerPoint 中的图表"）
    仍然开着。``ChartData.Workbook.Close()`` 之后第二张即可正常创建。

    kind: -4169 散点 / 51 纵向柱 / 57 **横向**条 / 4 面积 / 65 带标记折线。
    注意 57 是横条不是竖柱（实测横轴成了类别轴）。数值走 SeriesCollection，
    不依赖 Excel。
    """
    shp = drv.add_chart(slide, bbox, kind=int(kind), values=values,
                        categories=categories, name=name)
    try:
        chart = shp.Chart
        # 实测：只剩一个系列时 PowerPoint 仍带图例，标题写作"系列 1"。
        # 先置 False（会连标题一起清掉——正好），需要时再打开并显式设标题。
        try:
            chart.HasTitle = False
            chart.HasLegend = bool(legend)
        except Exception:                                   # noqa: BLE001
            pass
        for area in ("ChartArea", "PlotArea"):
            try:
                getattr(chart, area).Format.TextFrame2.TextRange.Font.Size = float(size)
            except Exception:                               # noqa: BLE001
                pass
        if series_rgb is not None:
            coll = chart.SeriesCollection()
            for i in range(1, int(coll.Count) + 1):
                try:
                    coll(i).Format.Line.ForeColor.RGB = _ole(series_rgb)
                except Exception:                           # noqa: BLE001
                    pass
        # add_chart 内部已经 Close(False) 关掉了数据工作簿；这里**不要**再碰
        # ChartData：二次访问会重开工作簿，再关一次会把 COM 连接弄断
        # （实测 "对象没有连接到服务器" 0x800401FD）。
    except Exception:                                       # noqa: BLE001
        pass
    return shp


def axes_box(drv, slide, name: str, bbox: Sequence[float], *,
             x_ticks: Sequence[float] = (), y_ticks: Sequence[float] = (),
             tick: float = 5.0, rgb: int = 0x5C5C5C,
             labels: bool = True, size: float = 11.0,
             cn: str = "微软雅黑", en: str = "Arial") -> dict:
    """Use for any coordinate frame: axis lines plus ticks, drawn with shapes.

    ``x_ticks`` / ``y_ticks`` are fractional positions (0..1) along the axis.
    Returns the shapes so a caller can animate them before the data appears.
    """
    x, y, w, h = bbox
    made = {"frame": [], "ticks": [], "labels": []}
    frame = _shape(drv, slide, 1, x, y, w, h, name, fill=None, line=rgb)
    frame.Fill.Visible = 0
    frame.Line.Weight = 1.25
    made["frame"].append(frame)
    for frac in x_ticks:
        tx = x + w * float(frac)
        ln = slide.Shapes.AddLine(tx, y + h, tx, y + h + tick)
        ln.Line.ForeColor.RGB = _ole(rgb)
        ln.Line.Weight = 1.0
        ln.Name = f"{name}-x{int(round(frac * 100))}"
        made["ticks"].append(ln)
        if labels:
            made["labels"].append(_text(drv, slide, f"{ln.Name}-cap",
                                        tx - 22, y + h + tick + 2, 44, 16,
                                        f"{frac:g}", size=size, rgb=rgb,
                                        cn=cn, en=en, align=2))
    for frac in y_ticks:
        ty = y + h * (1 - float(frac))
        ln = slide.Shapes.AddLine(x, ty, x - tick, ty)
        ln.Line.ForeColor.RGB = _ole(rgb)
        ln.Line.Weight = 1.0
        ln.Name = f"{name}-y{int(round(frac * 100))}"
        made["ticks"].append(ln)
        if labels:
            made["labels"].append(_text(drv, slide, f"{ln.Name}-cap",
                                        x - tick - 44, ty - 8, 40, 16,
                                        f"{frac:g}", size=size, rgb=rgb,
                                        cn=cn, en=en, align=3))
    return made


def polyline(drv, slide, name: str, points: Sequence[Sequence[float]], *,
             rgb: int = 0x123A63, weight: float = 2.5,
             arrow_end: bool = False) -> Any:
    """Use for a measured curve / trend line / force path through N points.

    Freeform (not a series of separate segments) so it stays one editable object
    and can be animated or morphed as a whole.
    """
    pts = [(float(px), float(py)) for px, py in points]
    if len(pts) < 2:
        raise ValueError("polyline needs at least two points")
    try:
        import win32com.client as _w  # noqa: F401
        ff = slide.Shapes.BuildFreeform(1, pts[0][0], pts[0][1])  # msoEditingAuto
        for px, py in pts[1:]:
            ff.AddNodes(0, 1, px, py)        # msoSegmentLine, msoEditingAuto
        shp = ff.ConvertToShape()
    except Exception as exc:                 # noqa: BLE001
        raise RuntimeError(f"polyline: BuildFreeform failed: {exc}") from exc
    shp.Name = name
    shp.Fill.Visible = 0
    shp.Line.ForeColor.RGB = _ole(rgb)
    shp.Line.Weight = weight
    if arrow_end:
        try:
            shp.Line.EndArrowheadStyle = 3
        except Exception:                    # noqa: BLE001
            pass
    return shp


def baseline(drv, slide, name: str, bbox: Sequence[float], *,
             tone: int = 0xEDEDED) -> Any:
    """Use as the ground/rail under any apparatus drawing.

    Without a common baseline the parts read as scattered boxes -- the single
    most common "this looks AI-made" failure in schematic figures.
    """
    x, y, w, h = bbox
    shp = _shape(drv, slide, 1, x, y, w, max(h, 3), name, fill=tone, line_visible=False)
    return shp


def axis_line(drv, slide, name: str, start: Sequence[float],
              end: Sequence[float], *, rgb: int = 0x5C5C5C,
              weight: float = 1.0, dashed: bool = False) -> Any:
    """Use for the optical axis / centre line / motion path of a schematic."""
    (x1, y1), (x2, y2) = start, end
    line = slide.Shapes.AddLine(x1, y1, x2, y2)
    line.Line.ForeColor.RGB = _ole(rgb)
    line.Line.Weight = weight
    if dashed:
        line.Line.DashStyle = 4
    line.Name = name
    return line


def outline_state(shape, rgb: int, weight: float = 3.0) -> Any:
    """Use to mark state (selected / failing / within tolerance) on a shared object.

    The outline is interpolated by Morph, so "this one is now red" travels
    smoothly when the same object appears on the next page.
    """
    shape.Line.Weight = weight
    shape.Line.ForeColor.RGB = _ole(rgb)
    return shape


def shape_step(drv, slide, name: str, bbox: Sequence[float], *, kind: int,
               fill: Optional[int] = None, line: Optional[int] = None,
               weight: float = 1.0) -> Any:
    """Use when the *same thing* changes shape between two pages.

    Measured 2026-11-30: Morph interpolates geometry between **different presets**
    as long as the name matches (circle -> square produced genuine intermediate
    shapes; area ratio matched 1/(pi/4) within 0.5%). The tutorials call this
    impossible because PowerPoint names shapes differently on each page; we
    control the name, so the limitation does not apply to us.

    Narrative examples: a droplet stretches into an ellipse, a beam spot shrinks
    to a point, a disc becomes a wheel. Do not use it as a decorative "circle
    turns into square" -- the audience will ask why.
    """
    x, y, w, h = bbox
    return _shape(drv, slide, kind, x, y, w, h, name, fill=fill, line=line,
                  line_visible=bool(line)) if weight == 1.0 else _weighted(
        drv, slide, kind, x, y, w, h, name, fill, line, weight)


def _weighted(drv, slide, kind, x, y, w, h, name, fill, line, weight):
    shp = _shape(drv, slide, kind, x, y, w, h, name, fill=fill, line=line,
                 line_visible=bool(line))
    shp.Line.Weight = weight
    return shp


def tag_morph(shape, name: str):
    """Use to declare "this object continues onto the next page".

    Morph pairs by name; only objects carrying ``!!k-`` should continue. Tagging
    a shape that exists on one page only makes the effect pop instead of morph.
    """
    if not name.startswith("!!k-"):
        name = "!!k-" + name.lstrip("!")
    shape.Name = name
    return shape


OPERATIONS = [
    ("picture_in_shape", picture_in_shape,
     "图片要跟着版式走（推镜、放大）时用；图片成为形状的填充，容器改名/换位即可带图"),
    ("callout", callout,
     "要让一个标签指向图上某个具体部件时用；自带引线，标签名带 -cap 视为细排"),
    ("three_line_table", three_line_table,
     "任何多行表格；原生表格对象，支持合并单元格"),
    ("kpi_row", kpi_row,
     "2~3 个头条数字；每块含数值/标签/单位，单位行要回答『所以呢』"),
    ("legend", legend,
     "图上有 4 个以上带标注部件时用；用右栏图例代替穿插引线"),
    ("image_strip", image_strip,
     "图片轮播/胶卷：纵向排图 + 当前张置顶上移；下一页整体位移 + 换当前张（学术汇报少用）"),
    ("reveal_list", reveal_list,
     "多段列表逐条出现：默认即按段落 build（写 p:bldP），after previous；单段请勿使用"),
    ("bar_row", bar_row,
     "用形状搭一组柱：值/上限决定高度；配合 reveal_bars 可逐根生长"),
    ("origin_figure", origin_figure, "Origin 出图并插入（EMF 矢量；失败则退回 matplotlib）"),
    ("emphasis_numbers", emphasis_numbers,
     "数字与单位换罗马/衬线字体并加粗放大，与中文分开（细空格）"),
    ("strip_placeholders", strip_placeholders, "删空占位符（版式提示文字）"),
    ("fit_text", fit_text, "把文本框缩到文字实际大小（单行才收宽度）"),
    ("deco_band", deco_band, "边缘半透明竖带（≤15% 不透明度），给页面一个\"地\""),
    ("title_rule", title_rule, "标题旁短线，把标题钉在版面上"),
    ("subtitle_block", subtitle_block, "副标题旁小色块，最便宜的一级层级线索"),
    ("page_numbers", page_numbers,
     "全篇启用页码域（不是手打数字）；删页后自动重排"),
    ("equation", equation, "原生公式：真 Word 建式→剪贴板→粘贴（失败退富文本）"),
    ("text_formula", text_formula,
     "OMML 不可信时的公式：富文本真上下标，处处能打开（不可搜索）"),
    ("native_chart", native_chart,
     "原生可编辑图表（散点/折线/柱）；内部关掉图表数据工作簿，否则第二次起建不出来"),
    ("axes_box", axes_box,
     "坐标框 + 刻度：先出框，再长数据；返回形状以便做渐进动画"),
    ("polyline", polyline,
     "折线/趋势线/力路：一个 Freeform 对象，可整体动画或 Morph"),
    ("reveal_chart", reveal_chart,
     "数据页标配：坐标轴先淡入，再逐根长出；顺序比效果本身更重要"),
    ("pose", pose,
     "表达物理过程（摆动/转动/偏转）：同名不同角度，Morph 会插值角度"),
    ("reveal_bars", reveal_bars,
     "让柱逐根从基线长出（wipe 向上，after previous）；比淡入更符合『数据在长』"),
    ("baseline", baseline,
     "任何装置/光路图的底座与基准线；没有它，零件会读成散落的方框"),
    ("axis_line", axis_line,
     "光轴、中心线、运动路径；虚线表示『计划中的路径』"),
    ("outline_state", outline_state,
     "用轮廓标记状态（选中/告警/达标）；Morph 会插值线色与线宽"),
    ("shape_step", shape_step,
     "同一个东西在两页之间变形时用（同名、不同预设）；Morph 会插值几何，慎用于装饰"),
    ("tag_morph", tag_morph,
     "声明这个对象要延续到下一页（成功命名 !!k-）；只出现在一页的不要标"),
]


def catalog() -> list[dict]:
    return [{"name": n, "trigger": d,
             "signature": f"{n}{_sig(fn)}"}
            for n, fn, d in OPERATIONS]


def _sig(fn) -> str:
    import inspect
    try:
        return str(inspect.signature(fn))
    except (TypeError, ValueError):
        return "(...)"


def main(argv: list[str] | None = None) -> int:
    for stream in (sys.stdout, sys.stderr):
        enc = (getattr(stream, "encoding", "") or "").lower().replace("-", "")
        if enc != "utf8":
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")  # type: ignore[union-attr]
            except (AttributeError, ValueError):
                pass

    args = list(sys.argv[1:] if argv is None else argv)
    if not args or args[0] in ("--list", "-l"):
        print("packaged operations (call these instead of hand-placing shapes)\n")
        for row in catalog():
            print(f"  {row['name']:18s} {row['trigger']}")
            print(f"  {'':18s} {row['signature']}")
        print("\nreferences/20-operations.md 有同样内容的说明与例子。")
        return 0
    if args[0] in ("--json", "-j"):
        print(json.dumps(catalog(), ensure_ascii=False, indent=2))
        return 0
    if args[0] in ("--describe", "-d") and len(args) > 1:
        wanted = args[1]
        for n, fn, d in OPERATIONS:
            if n == wanted:
                print(f"{n}{_sig(fn)}\n\n{d}\n")
                print((fn.__doc__ or "").strip())
                return 0
        print(f"unknown operation: {wanted}", file=sys.stderr)
        return 2
    print(__doc__)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
