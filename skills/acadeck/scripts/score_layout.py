#!/usr/bin/env python
"""Score a deck's layout/typography against the rules the skill actually teaches.

This is not a linter for crashes -- it is the judgement a reviewer applies, made
executable: is the page balanced, is the type hierarchy readable, is there one
thing to look at, are the numbers meaningful, does the colour count stay low.

Every rule below traces to a document or a measured source:

* `07-elements-and-continuity.md` -- body <=2 lines, lists <=3, <=2 colours/page
* `08-review-visual.md`         -- R1..R10 review checklist
* `06-figures-and-formulas.md`  -- figure margins, caption sizes
* video study (`05`, `05b`)     -- body >=18pt, 1-2 points/page, <=1s transition
* APS guidance                  -- body >=24pt ideally, axis labels >=18pt

Usage
-----
    python score_layout.py deck.pptx
    python score_layout.py deck.pptx --json score.json --md score.md
    python score_layout.py deck.pptx --slide 7        # one page
    python score_layout.py deck.pptx --min-score 80   # exit 1 when below

Exit codes: 0 all slides pass, 1 some slide below --min-score, 2 cannot read.
"""
from __future__ import annotations

import argparse
import json
import re
import sys
import zipfile
from dataclasses import dataclass, field
from pathlib import Path

from lxml import etree

P = "http://schemas.openxmlformats.org/presentationml/2006/main"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG = "http://schemas.openxmlformats.org/package/2006/relationships"
EMU_PT = 12700

BODY_MIN_PT = 18.0          # guideline, not a hard rule (see 07 §3)
ANNOT_MIN_PT = 12.0
# Declared fine print is exempt: figure labels, axis ticks, citations, formulas,
# units. Refusing small text outright would forbid legitimate scientific figures.
FINE_MARKERS = ("-cap", "-axis", "-cite", "-fine", "-note", "-tick", "-unit")
TITLE_MIN_PT = 28.0
MAX_COLORS = 2          # accent + neutral; 4+ reads as clutter
MAX_FONTS = 4           # calibrated on a real deck: 5 faces, one of them a math font
MATH_FONTS = {"cambria math", "symbol", "noto sans math", "stix", "latin modern math"}
# Tutorial advice: use faces that stay legible at distance (黑体/微软雅黑); the
# calligraphic faces below were literally shown as counter-examples (方方正正
# 的舒体/彩云/隶书 read as decoration, not content).
DISPLAY_FONTS = {"方正舒体", "华文彩云", "华文隶书", "隶书", "行楷", "草书",
                 "舒体", "彩云", "华文行楷", "方正姚体", "幼圆", "琥珀"}
MAX_TYPE_SIZES = 5          # 超过 5 级才算多；真正的问题见下面的"近似/离阶"
INSET_TOP_PT = 30.0     # design system: top is tighter than the other edges
CORE_INSET_PT = 36.0    # left / right / bottom


def _force_utf8_stdout() -> None:
    for stream in (sys.stdout, sys.stderr):
        enc = (getattr(stream, "encoding", "") or "").lower().replace("-", "")
        if enc != "utf8":
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")  # type: ignore[union-attr]
            except (AttributeError, ValueError):
                pass


# --------------------------------------------------------------------------- #
@dataclass
class ShapeInfo:
    name: str
    kind: str
    x: int
    y: int
    cx: int
    cy: int
    texts: list[str] = field(default_factory=list)
    sizes: list[float] = field(default_factory=list)
    fonts: set[str] = field(default_factory=set)
    colors: set[str] = field(default_factory=set)
    is_picture: bool = False
    is_placeholder: bool = False
    runs_total: int = 0
    runs_bold: int = 0
    chart_parts: list = field(default_factory=list)   # 图表部件 XML 片段（查标签/轴线）
    is_decorative: bool = False
    is_title: bool = False
    px_width: int = 0
    run_styles: list = field(default_factory=list)   # [(size, hex|None)]
    paragraphs: list = field(default_factory=list)   # one entry per a:p

    @property
    def text(self) -> str:
        return "".join(self.texts)

    @property
    def area(self) -> int:
        return max(self.cx, 0) * max(self.cy, 0)


@dataclass
class PageInfo:
    index: int
    shapes: list[ShapeInfo] = field(default_factory=list)
    slide_w: int = 0
    slide_h: int = 0
    transition: str = ""
    transition_ms: int = 0
    anim_steps: int = 0
    run_styles: list = field(default_factory=list)   # [(size, hex_color|None)]
    omath: int = 0                 # native math objects on the slide
    fake_math: list = field(default_factory=list)    # text runs that pretend to be math
    slidenum_fields: int = 0
    field_texts: set = field(default_factory=set)   # text inside a:fld (slidenum)
    all_text: str = ""             # every a:t on the slide, tables included
    chars: int = 0                 # visible characters on the slide
    line_spacings: list = field(default_factory=list)   # ratios, 1.0 = single


@dataclass
class Finding:
    level: str          # block | warn | tip
    rule: str
    message: str
    advice: str
    penalty: int


# --------------------------------------------------------------------------- #
def slide_order(zf: zipfile.ZipFile) -> list[str]:
    names = [n for n in zf.namelist() if re.fullmatch(r"ppt/slides/slide\d+\.xml", n)]
    fallback = sorted(names, key=lambda n: int(re.search(r"(\d+)", Path(n).stem).group(1)))  # type: ignore[union-attr]
    try:
        pres = etree.fromstring(zf.read("ppt/presentation.xml"))
        rels = etree.fromstring(zf.read("ppt/_rels/presentation.xml.rels"))
    except (KeyError, etree.XMLSyntaxError):
        return fallback
    tgt = {}
    for rel in rels.iter(f"{{{PKG}}}Relationship"):
        t = (rel.get("Target") or "").lstrip("/")
        tgt[rel.get("Id")] = t if t.startswith("ppt/") else "ppt/" + t
    out = []
    lst = pres.find(f"{{{P}}}sldIdLst")
    if lst is not None:
        for sid in lst:
            part = tgt.get(sid.get(f"{{{R}}}id"), "")
            if part in names:
                out.append(part)
    return out or fallback


def _num(v, default=0):
    try:
        return int(float(v))
    except (TypeError, ValueError):
        return default


def _image_px(blob: bytes) -> int:
    """Pixel width from a PNG/JPEG header (no decoding).

    Written with explicit byte values so no escape sequences are involved.
    """
    png_sig = bytes([0x89, 0x50, 0x4E, 0x47])          # .PNG
    if blob[:4] == png_sig:
        return int.from_bytes(blob[16:20], "big")
    if blob[:2] == bytes([0xFF, 0xD8]):                 # JPEG SOI
        i = 2
        while i < len(blob) - 9:
            if blob[i] != 0xFF:
                i += 1
                continue
            marker = blob[i + 1]
            seg = int.from_bytes(blob[i + 2:i + 4], "big")
            if marker in (0xC0, 0xC1, 0xC2):
                return int.from_bytes(blob[i + 7:i + 9], "big")
            i += 2 + seg
    return 0


def _chart_parts(zf, slide_part: str) -> list:
    """Collect the chart XML that belongs to one slide (labels + line widths)."""
    rels_name = slide_part.replace("slides/", "slides/_rels/") + ".rels"
    out: list[str] = []
    try:
        rels = etree.fromstring(zf.read(rels_name))
    except KeyError:
        return out
    for rel in rels:
        target = str(rel.get("Target") or "")
        if "chart" not in target:
            continue
        path = target.lstrip("/")
        if not path.startswith("ppt/"):
            path = "ppt/" + path.replace("../", "")
        try:
            out.append(zf.read(path).decode("utf-8", "ignore"))
        except KeyError:
            continue
    return out


def read_page(zf: zipfile.ZipFile, part: str, index: int,
              sw: int, sh: int, media: dict[str, bytes] | None = None) -> PageInfo:
    root = etree.fromstring(zf.read(part))
    page = PageInfo(index=index, slide_w=sw, slide_h=sh)
    page.chart_parts = _chart_parts(zf, part)

    tr = root.find(f"{{{P}}}transition")
    if tr is not None:
        kids = [etree.QName(c).localname for c in tr
                if etree.QName(c).localname not in ("sndAc", "extLst")]
        page.transition = ",".join(kids)
        spd = tr.get("spd", "")
        page.transition_ms = {"slow": 1000, "med": 750, "fast": 500}.get(spd, 0)

    # Text-volume and leading: two numbers the academic PPT tutorials give
    # explicitly (<=200 characters per slide, 0.9-1.5x line spacing).
    page.all_text = " ".join((t.text or "").strip()
                             for t in root.iter(f"{{{A}}}t"))
    page.chars = sum(len((t.text or "").strip())
                     for t in root.iter(f"{{{A}}}t"))

    # run-level styles: size + text colour, needed for "small AND grey" checks
    for rpr in root.iter(f"{{{A}}}rPr"):
        if not rpr.get("sz"):
            continue
        size = int(rpr.get("sz")) / 100.0
        hexv = None
        fill = rpr.find(f"{{{A}}}solidFill")
        if fill is not None:
            clr = fill.find(f"{{{A}}}srgbClr")
            if clr is not None:
                hexv = (clr.get("val") or "").upper() or None
        page.run_styles.append((size, hexv))

    # native math vs characters that merely look like math
    M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
    page.omath = len(list(root.iter(f"{{{M_NS}}}oMath")))
    MATHY = set("₀₁₂₃₄₅₆₇₈₉⁰¹²³⁴⁵⁶⁷⁸⁹ₓ√≈≤≥±×÷∑∫")
    in_math: set = set()
    for om in root.iter(f"{{{M_NS}}}oMath"):
        for t in om.iter(f"{{{A}}}t"):
            in_math.add(id(t))
    for t in root.iter(f"{{{A}}}t"):
        if id(t) in in_math:
            continue
        txt = (t.text or "").strip()
        if txt and any(ch in MATHY for ch in txt):
            page.fake_math.append(txt[:24])

    page.slidenum_fields = 0
    for fld in root.iter(f"{{{A}}}fld"):
        if fld.get("type") == "slidenum":
            page.slidenum_fields += 1
            # 域里也存着缓存文本（"7"）。不排除掉，规则会把"页码域"判成
            # "手打页码"，凡是用了正规模板的页面全部误报（实测 10 页全中）。
            for t in fld.iter(f"{{{A}}}t"):
                if t.text:
                    page.field_texts.add(t.text.strip())
    for ln in root.iter(f"{{{A}}}lnSpc"):
        pct = ln.find(f"{{{A}}}spcPct")
        if pct is None or not pct.get("val"):
            continue
        try:
            ratio = int(pct.get("val")) / 100000.0
        except ValueError:
            continue
        if ratio > 0:
            page.line_spacings.append(round(ratio, 3))

    page.anim_steps = len([c for c in root.iter(f"{{{P}}}cTn")
                           if c.get("presetClass") and c.get("presetClass") != "emph"])

    for el in root.iter():
        kind = etree.QName(el).localname
        if kind not in ("sp", "pic", "graphicFrame", "grpSp", "cxnSp"):
            continue
        c_nv = el.find(f".//{{{P}}}cNvPr")
        if c_nv is None:
            continue
        xfrm = el.find(f".//{{{A}}}xfrm")
        x = y = cx = cy = 0
        if xfrm is not None:
            off, ext = xfrm.find(f"{{{A}}}off"), xfrm.find(f"{{{A}}}ext")
            if off is not None:
                x, y = _num(off.get("x")), _num(off.get("y"))
            if ext is not None:
                cx, cy = _num(ext.get("cx")), _num(ext.get("cy"))

        styles: list = []
        for rpr in el.iter(f"{{{A}}}rPr"):
            if not rpr.get("sz"):
                continue
            try:
                rsz = int(rpr.get("sz")) / 100.0
            except ValueError:
                continue
            rh = None
            sf = rpr.find(f"{{{A}}}solidFill")
            if sf is not None:
                cl = sf.find(f"{{{A}}}srgbClr")
                if cl is not None:
                    rh = (cl.get("val") or "").upper() or None
            styles.append((rsz, rh))

        info = ShapeInfo(name=c_nv.get("name") or f"<{kind}>", kind=kind,
                         x=x, y=y, cx=cx, cy=cy,
                         is_picture=(kind == "pic"))
        # a title is a title even when the layout gives it a smaller size than
        # our 28pt guideline: placeholder type is the authoritative signal
        if any(True for _ in el.iter(f"{{{P}}}ph")):
            info.is_placeholder = True
        for ph in el.iter(f"{{{P}}}ph"):
            if (ph.get("type") or "").lower() in ("title", "ctrtitle"):
                info.is_title = True
        # 命名约定也是信号：很多构建者用纯文本框做标题（不是占位符），
        # 名字以 -title 结尾。只认占位符会把这类页面的标题判成"无名正文"，
        # 于是"正文比标题还大"这条根本触发不了（p20 实测）。
        if not info.is_title and str(c_nv.get("name") or "").rstrip().endswith("-title"):
            info.is_title = True
        info.is_decorative = info.name.startswith(("deco-", "!!scene-")) or (
            not el.findall(f".//{{{A}}}t") and kind == "sp")

        # Table cells are not body copy: they follow the table's own size rules
        # and would otherwise be judged against the 18pt body floor.
        is_table = kind == "graphicFrame" and el.find(f".//{{{A}}}tbl") is not None
        for t in el.iter(f"{{{A}}}t"):
            if t.text and not is_table:
                info.texts.append(t.text)
        for rpr in el.iter(f"{{{A}}}rPr"):
            info.runs_total += 1
            if str(rpr.get("b") or "") in ("1", "true"):
                info.runs_bold += 1
            if rpr.get("sz"):
                info.sizes.append(int(rpr.get("sz")) / 100.0)
            for attr in ("latin", "ea"):
                face = rpr.find(f"{{{A}}}{attr}")
                if face is not None and face.get("typeface"):
                    info.fonts.add(face.get("typeface"))
        # explicit colour and line colour both count as "a colour in use"
        for clr in el.iter(f"{{{A}}}srgbClr"):
            v = (clr.get("val") or "").upper()
            if v and v not in ("FFFFFF", "000000", "FAFAF7"):
                info.colors.add(v)
        info.run_styles = styles
        info.paragraphs = [
            "".join((t.text or "") for t in para.iter(f"{{{A}}}t")).strip()
            for para in el.iter(f"{{{A}}}p")
        ]
        page.shapes.append(info)
    return page


def colour_families(hexes: set[str], min_sat: float = 0.12,
                    bucket_deg: int = 40) -> set[str]:
    """Group hex colours into perceptual families (same hue + similar tint).

    Counting raw hex values punishes correct designs: an accent plus three tints
    of it is ONE colour, not four. Near-greys are ignored entirely -- they are
    the neutral ground, not a colour decision.
    """
    import colorsys
    fams: set[str] = set()
    for h in hexes:
        h = h.strip().lstrip("#")
        if len(h) != 6:
            continue
        try:
            r, g, b = (int(h[i:i + 2], 16) / 255.0 for i in (0, 2, 4))
        except ValueError:
            continue
        hh, ll, ss = colorsys.rgb_to_hls(r, g, b)
        if ss < min_sat or ll < 0.06 or ll > 0.97:
            continue                      # grey / near-black / near-white
        fams.add(f"h{int(hh * 360) // bucket_deg * bucket_deg:03d}")
    return fams


def _is_plate(shape: ShapeInfo, canvas: int) -> bool:
    """A big text-less shape that bleeds to the edges is a background plate.

    Treating it as content produces two false alarms at once: "outside margin"
    and "unbalanced", even though the page is fine.
    """
    if shape.text.strip() or shape.is_picture:
        return False
    return shape.area / canvas >= 0.18


def score_page(page: PageInfo, is_cover: bool = False) -> tuple[int, list[Finding]]:
    """100 points minus penalties, with the reason for every deduction."""
    findings: list[Finding] = []

    def add(level: str, rule: str, msg: str, advice: str, penalty: int) -> None:
        findings.append(Finding(level, rule, msg, advice, penalty))

    texts = [s for s in page.shapes if s.text.strip()]
    canvas0 = max(page.slide_w * page.slide_h, 1)
    visual = [s for s in page.shapes if s.is_picture
              or s.kind == "graphicFrame"
              or (s.kind == "grpSp" and len(s.texts) == 0)]
    # a diagram built from native shapes is still a diagram: >=6 text-less
    # shapes that are not background plates
    bare = [s for s in page.shapes
            if not s.text.strip() and not s.is_picture
            and not _is_plate(s, canvas0)]
    if len(bare) >= 6:
        visual.extend(bare)
    deco = [s for s in page.shapes if s.is_decorative]

    # --- R1 title ---------------------------------------------------------
    titled = any(s.is_title for s in texts) or any(
        s.sizes and max(s.sizes) >= TITLE_MIN_PT for s in texts)
    if not titled:
        add("warn", "no-title", "这页没有一眼能认出的标题（没有 ≥28pt 的文本）",
            "每页都要有标题；标题写结论，不要写栏目名", 12)

    # --- R2 one thing to look at -----------------------------------------
    if (not is_cover) and not visual and len([s for s in texts if s.sizes and max(s.sizes) >= 20]) <= 1:
        # 这条曾经是 -10 罚分，结果构建者为了消掉它，在 15 个文字页塞了同一种
        # "紧凑数据带"——为分数做设计。改成提示：文字页可以成立，只要前后页有图。
        add("tip", "no-visual", "这页只有文字，没有可看的东西",
            "如果前后页已经有图，这页可以只是过渡；否则补一个信息型对象", 3)

    # --- R3 body size -----------------------------------------------------
    def is_fine(shape: ShapeInfo) -> bool:
        return any(mk in shape.name.lower() for mk in FINE_MARKERS)

    small = [(s.name, min(s.sizes)) for s in texts
             if s.sizes and min(s.sizes) < ANNOT_MIN_PT and not is_fine(s)]
    body_small = [(s.name, min(s.sizes)) for s in texts
                  if s.sizes and min(s.sizes) < BODY_MIN_PT
                  and len(s.text.strip()) >= 20 and not s.is_decorative
                  and not is_fine(s)]
    if small:
        add("warn", "font-small", f"{len(small)} 处文本小于 {ANNOT_MIN_PT:.0f}pt："
            f"{', '.join(n for n, _ in small[:3])}",
            f"小于 {ANNOT_MIN_PT:.0f}pt 通常投影看不清；确有必要（图内标注/刻度/引用）"
            f"就把形状名加上标记之一 {FINE_MARKERS}，记录这是有意的", 8)
    elif body_small:
        add("warn", "body-small", f"{len(body_small)} 处正文小于 {BODY_MIN_PT:.0f}pt："
            f"{', '.join(f'{n}({v:.0f}pt)' for n, v in body_small[:3])}",
            "正文提到 18pt 以上；观众在最后一排要能读", 8)

    # --- R4 text volume ---------------------------------------------------
    body_text = "".join(s.text for s in texts
                        if s.sizes and ANNOT_MIN_PT <= max(s.sizes) < TITLE_MIN_PT)
    cjk = len(re.findall(r"[\u4e00-\u9fff]", body_text))
    if cjk > 120:
        add("warn", "text-heavy", f"正文 {cjk} 个汉字（建议 ≤60）",
            "一页只讲一个点；把后半页拆到下一页，或改成图", 10)
    # 段落数看 a:p，不能看 run 数：中英混排的一行会被拆成多个 run，
    # 实测把"一行三句"判成"8 段"。
    longest_line = 0
    for sh in page.shapes:
        n = sum(1 for para in sh.paragraphs if para.strip()) if sh.paragraphs else 0
        longest_line = max(longest_line, n)
    if longest_line > 4 and not is_cover:
        add("tip", "many-paragraphs", f"有一处文本 {longest_line} 段",
            "正文块压到 2 行以内；超过就改写或分页", 4)

    # --- R5 colour count --------------------------------------------------
    used = colour_families({c for s in page.shapes for c in s.colors})
    if len(used) > MAX_COLORS:
        add("warn", "too-many-colours",
            f"用了 {len(used)} 个色系：{', '.join(sorted(used))}",
            f"单页 ≤{MAX_COLORS} 个色系（强调色 + 中性色）；"
            f"同一色系的深浅算同一种，不要用不同色相", 8)

    # --- R6 font families -------------------------------------------------
    fonts = set()
    for s in texts:
        fonts |= s.fonts
    fonts = {f for f in fonts if f.strip().lower() not in MATH_FONTS}
    fancy = {f for f in fonts if any(d in f for d in DISPLAY_FONTS)}
    if fancy:
        add("warn", "fancy-font",
            f"用了装饰性字体：{'、'.join(sorted(fancy))}",
            "投影下看不清；换成黑体/微软雅黑，把手写效果留给名字或标题一处", 6)
    if len(fonts) > MAX_FONTS:
        add("warn", "too-many-fonts", f"{len(fonts)} 种字体：{', '.join(sorted(fonts))[:60]}",
            "中文一种 + 西文一种即可；字体种类比字号更影响观感", 6)

    # --- R7 type scale ----------------------------------------------------
    # 公式形状没有 a:t 文本，只看 text 会把它们的字号漏掉（实测：一页 4 种字号
    # 只报出 2 种）。改为收集所有 run 的字号，包括 OMML 里的。
    all_sizes = [round(v, 1) for s in page.shapes for v, _c in s.run_styles]
    sizes = sorted(set(all_sizes))
    if len(sizes) > MAX_TYPE_SIZES:
        add("warn", "too-many-sizes", f"{len(sizes)} 个字号：{sizes}",
            "全篇 3~5 级就够（标题/副标题/正文/注释/数字）", 7)
    elif len(sizes) == MAX_TYPE_SIZES:
        add("tip", "many-sizes", f"{len(sizes)} 个字号：{sizes}",
            "确认每一级都有明确用途，没有临时调出来的字号", 3)
    if len(sizes) >= 2:
        ratio = sizes[-1] / max(sizes[0], 1)
        if ratio < 1.8 and len(texts) > 3:
            add("tip", "weak-hierarchy", f"最大/最小字号只有 {ratio:.1f} 倍",
                "层级要拉开：标题至少是正文的 1.8 倍，否则看起来一样重", 5)

    # --- R7a decimal consistency -----------------------------------------
    # 视觉评审实测：表格里一行写 0.7、另一行写 11、再一行 25.1，纵向扫下来像错位。
    # 同一页的数值列应该对齐小数位（或统一取整）。
    import re as _re2
    decimals = {len(m.group(2)) for m in
                _re2.finditer("([0-9]+)[.]([0-9]+)", page.all_text)}
    if len(decimals) >= 2 and page.chars > 40:
        add("tip", "inconsistent-decimals",
            f"同页数字的小数位不统一（{'/'.join(str(d) for d in sorted(decimals))} 位）",
            "同一列的数值统一小数位或统一取整；纵向对比时才读得顺", 3)

    # --- R7a1 cover composition -------------------------------------------
    # 封面只放四件事（标题/副标题/元信息/锚点）。实测反例：元信息与日期掉到
    # 12pt 灰（图注规格），另有一行实验细节挂在页脚——两者都该拦。
    if is_cover:
        for sh in page.shapes:
            if sh.is_title or not sh.text.strip():
                continue
            sizes_here = [sz for sz, _c in sh.run_styles]
            if not sizes_here:
                continue
            sz = max(sizes_here)
            if sz < 16.0:
                add("warn", "cover-meta-small",
                    f"封面辅助信息只有 {sz:g}pt（{sh.name}）",
                    "元信息/日期用 16–20pt；封面不放图注", 5)
            # 副标题与标题的比例：0.45–0.55 最稳；掉到 0.35 以下就成了脚注
            if "sub" in sh.name.lower():
                t_sizes = [v for o in page.shapes if o.is_title for v, _c in o.run_styles]
                if t_sizes and sz < max(t_sizes) * 0.35:
                    add("tip", "cover-sub-small",
                        f"封面副标题 {sz:g}pt，只有标题的 {sz / max(t_sizes):.2f} 倍",
                        "副标题取标题的 0.45–0.55 倍；低于 0.35 会被读成脚注", 3)
            if any(k in sh.name for k in ("-cap", "-note")) and sz < 14.0:
                add("warn", "cover-caption",
                    f"封面上出现了图注式小字（{sh.name} {sz:g}pt）",
                    "封面不放图注；这句话要么升进副标题，要么删掉", 5)

    # 浅灰小字：<14pt 且亮度 > 0.45 就是"看不见"
    for sh in page.shapes:
        if not sh.text.strip() or any(k in sh.name for k in ("-cap", "-note", "-tick", "-unit", "-axis", "-cite")):
            continue
        for sz, hexv in sh.run_styles:
            if sz >= 14.0 or not hexv:
                continue
            try:
                r, g, b = (int(hexv[i:i + 2], 16) for i in (0, 2, 4))
            except ValueError:
                continue
            lum = (0.2126 * r + 0.7152 * g + 0.0722 * b) / 255.0
            if lum > 0.45:
                add("warn", "low-contrast-note",
                    f"{sh.name} 用 {sz:g}pt 浅灰 #{hexv}，投影下会消失",
                    "灰要深（#4A4A4A 以内）或放大到 14pt 以上", 4)
                break

    # --- R7a2 body must not out-shout the title ---------------------------
    # 视觉评审实测（p20）：正文断言 38pt、页标题 28pt，读者先读到的是副标题。
    # 机器能判：标题以外最大的 run 不该比标题大 10% 以上。
    title_sizes = [sz for sh in page.shapes if sh.is_title
                   for sz, _c in sh.run_styles]
    body_sizes = [sz for sh in page.shapes if not sh.is_title
                  for sz, _c in sh.run_styles]
    if title_sizes and body_sizes:
        t_max, b_max = max(title_sizes), max(body_sizes)
        if b_max > t_max * 1.10:
            add("warn", "body-outshouts-title",
                f"正文最大 {b_max:g}pt 超过标题 {t_max:g}pt 的 1.1 倍，主次颠倒",
                "标题保持全页最大；要强调的断言降到标题的 0.75 倍以内", 6)

    # --- R7b near-duplicate sizes ----------------------------------------
    # 32pt 与 36pt 并存在一页上，读起来不是"两级"，而是"没定好级别"
    # 数字强调会故意用 1.12 倍（ops.emphasis_numbers）；这种"少数 run 的微差"
    # 不是阶梯问题。判据：某个尺寸只被 ≤2 个 run 用到 → 视为强调，不参与近似判定。
    usage: dict[float, int] = {}
    for sh in page.shapes:
        for sz, _c in (sh.run_styles or []):
            usage[round(float(sz), 1)] = usage.get(round(float(sz), 1), 0) + 1
    for lo, hi in zip(sizes, sizes[1:]):
        if lo < 14.0:                 # 注释/图注层不参与"近似"判定
            continue
        if usage.get(round(lo, 1), 99) <= 2 or usage.get(round(hi, 1), 99) <= 2:
            continue                  # 强调用的字号，不算阶梯冲突
        if hi / max(lo, 1e-6) < 1.25:
            add("tip", "near-duplicate-sizes",
                f"{lo:g}pt 与 {hi:g}pt 只差 {hi / lo:.2f} 倍，读不出层级差别",
                "合并成一个字号；字号阶梯每级至少 1.25 倍", 3)

    # --- R7c fake math ----------------------------------------------------
    if page.fake_math:
        add("warn", "fake-math",
            f"{len(page.fake_math)} 处用字符拼数学（如 {'、'.join(page.fake_math[:3])}）",
            "公式一律用原生 OMML（inject_omml.py）；字符拼的下标在投影下会掉行", 6)
    elif page.omath and page.omath < 2:
        add("tip", "thin-math", f"只有 {page.omath} 个原生公式",
            "同页多个式子就都转成原生，别一半原生一半文字", 2)

    # --- R7d page-number sanity ------------------------------------------
    import re as _re
    typed_numbers = [t for t in (x.text.strip() for x in page.shapes)
                     if t and _re.fullmatch(r"0?\d{1,2}", t)
                     and t not in page.field_texts]
    # 章节号（"01""02"）也是纯数字，别把页码规则套在它身上：只有数值等于本页
    # 页码、或出现两个都等于页码的数字，才真的是"双页码"
    dupes = [t for t in typed_numbers if int(t) == page.index]
    if page.slidenum_fields and dupes:
        add("warn", "double-page-number",
            f"页码域之外还有一个手打的 {dupes[0]!r}（与本页页码相同）",
            "只留域（drv.show_page_number），手打的删掉——删页后它会错", 6)
    elif len(dupes) >= 2:
        add("tip", "two-numbers", f"页面上有两个页码数字（{dupes[:2]}）",
            "确认只留一个", 2)

    # --- R7e small AND grey ----------------------------------------------
    SMALL = 16.0
    EXEMPT = ("-cap", "-axis", "-cite", "-fine", "-note", "-tick", "-unit")
    grey_small = []
    for sh in page.shapes:
        if not sh.text.strip() or any(k in sh.name for k in EXEMPT):
            continue
        txt = sh.text.strip()
        if txt and _re.fullmatch(r"[0-9０-９]{1,3}", txt):
            continue                     # 章节号/编号：数字本身就是要淡
        for size, hexv in sh.run_styles:
            if size >= SMALL or not hexv:
                continue
            try:
                r, g, b = (int(hexv[i:i + 2], 16) for i in (0, 2, 4))
            except ValueError:
                continue
            lum = (0.2126 * r + 0.7152 * g + 0.0722 * b) / 255.0
            if 0.18 <= lum <= 0.62:
                grey_small.append((sh.name, size, hexv))
                break
    if grey_small:
        name0, size0, colour0 = grey_small[0]
        too_small = [g for g in grey_small if g[1] < 12.0]
        add("warn" if too_small else "tip", "small-grey-text",
            f"{len(grey_small)} 个文本对象又小又灰（如 {name0!r} {size0:g}pt #{colour0}）",
            "小字要么加深到近黑，要么放大到 16pt 以上；确属图注就把名字加上 "
            "-cap/-note 等标记", 6 if too_small else 3)

    # --- R8 balance -------------------------------------------------------
    canvas = max(page.slide_w * page.slide_h, 1)
    content = [s for s in page.shapes
               if not s.is_decorative and not _is_plate(s, canvas) and s.area > 0]
    on_canvas = [s for s in content
                 if s.x < page.slide_w and s.x + s.cx > 0
                 and s.y < page.slide_h and s.y + s.cy > 0]
    if on_canvas:
        x0 = min(s.x for s in on_canvas)
        y0 = min(s.y for s in on_canvas)
        x1 = max(s.x + s.cx for s in on_canvas)
        y1 = max(s.y + s.cy for s in on_canvas)
    else:
        x0 = y0 = 0
        x1, y1 = page.slide_w, page.slide_h

    if content and page.slide_w and page.slide_h:
        left = sum(s.area for s in content if s.x + s.cx / 2 < page.slide_w / 2)
        right = sum(s.area for s in content if s.x + s.cx / 2 >= page.slide_w / 2)
        total = left + right
        # one narrow column is centred on purpose; L/R share says nothing there
        # A composition that spans most of the width is intentional (image left,
        # annotation right): area share says nothing useful there. Only the
        # mid-range, genuinely lopsided cases are worth flagging.
        span = (x1 - x0) / page.slide_w if page.slide_w else 0
        single_column = span < 0.45 or span > 0.72
        if total:
            share = max(left, right) / total
            if share > 0.78 and not single_column:
                add("tip", "unbalanced-lr",
                    f"左右重量 {share * 100:.0f}% : {(1 - share) * 100:.0f}%",
                    "画面重心偏一侧；把一侧的注释/图例移到另一侧，或整体居中", 5)

        top = sum(s.area for s in content if s.y + s.cy / 2 < page.slide_h / 2)
        bottom = total - top
        if total and max(top, bottom) / total > 0.8 and not single_column:
            add("tip", "unbalanced-tb", "上下重量失衡",
                "标题区之外留出呼吸；内容块上下居中", 4)

        # margins: top is 30pt in this system, the other three are 36pt
        top_lim = INSET_TOP_PT * EMU_PT
        side_lim = CORE_INSET_PT * EMU_PT
        if (x0 < side_lim - 1 or x1 > page.slide_w - side_lim + 1
                or y0 < top_lim - 1 or y1 > page.slide_h - side_lim + 1):
            add("warn", "outside-margin", "有内容越出安全边距",
                f"左/右/下至少留 {CORE_INSET_PT:.0f}pt、上留 {INSET_TOP_PT:.0f}pt；"
                f"出血是设计选择，不能是意外", 6)

        coverage = (x1 - x0) * (y1 - y0) / (page.slide_w * page.slide_h)
        if coverage > 0.88:
            add("tip", "too-dense", f"内容占满 {coverage * 100:.0f}% 画布",
                "版心控制在 80% 以内；满版会让人不知道先看哪里", 5)
        elif coverage < 0.30 and len(content) > 2 and not single_column:
            add("tip", "too-empty", f"内容只占 {coverage * 100:.0f}% 画布",
                "留白本身不是问题；真正要看的是分布是否均匀（见 uneven-layout）", 3)

    # --- R7h 文字"饱满度"：字重与颜色 ---------------------------------------
    # 参考件 pt(1).pptx：粗体占 27% 的 run；正文 #2F2F2F/#333。
    # 我们的成品 11-15% 粗体 + #4A4A4A 次级文字，投影下就是"发虚、像 AI 写的"。
    total_runs = sum(sh.runs_total for sh in page.shapes)
    bold_runs = sum(sh.runs_bold for sh in page.shapes)
    if total_runs >= 8 and not is_cover:
        ratio = bold_runs / total_runs
        if ratio < 0.12:
            add("tip", "low-bold-ratio",
                f"本页只有 {ratio:.0%} 的 run 加粗（参考件 27%）",
                "标题与关键数字加粗；全篇 Regular 投影后发虚", 3)
    # 逐 run 统计粗体需要 XML 里的 b 属性；ShapeInfo.run_styles 只有字号与颜色，
    # 所以这里改用"页面级"代理：标题是否加粗（标题不加粗是最大问题）。
    for sh in page.shapes:
        if not sh.is_title:
            continue
        for sz, hexv in (sh.run_styles or []):
            if sz >= 24 and hexv and hexv.upper() in ("4A4A4A", "666666", "808080", "999999"):
                add("warn", "title-grey",
                    f"标题用了浅灰 #{hexv}（{sz:g}pt）",
                    "标题用近黑或主色，别用灰；灰只留给图注", 5)
    # 正文颜色过浅（每页只报一次，避免 102 条把分数压穿）
    grey_shapes = []
    for sh in page.shapes:
        if sh.is_title or sh.is_picture or not sh.text.strip():
            continue
        for sz, hexv in (sh.run_styles or []):
            if not hexv:
                continue
            if hexv.upper() in ("4A4A4A", "555555", "666666", "707070",
                                "808080", "999999", "AAAAAA"):
                grey_shapes.append((sh.name, sz, hexv.upper()))
                break
    if grey_shapes:
        name0, sz0, c0 = grey_shapes[0]
        add("warn", "body-grey",
            f"{len(grey_shapes)} 处正文用浅灰（如 {name0} #{c0} {sz0:g}pt）",
            "正文用 #1A1A1A/#2F2F2F；灰字投影后会消失，像没写完", 5)

    # --- R7j 数字要与文字分开（用户 2026-12-07 要求）---------------------
    # 数字与中文同字体同字重时会"混成一团"。做法：数字换衬线罗马体 + 加粗 + 略放大
    # （ops.emphasis_numbers）。这里只判"该做没做"：正文里有数字、却一个衬线字体都没用。
    SERIF = ("CAMBRIA", "TIMES", "GEORGIA", "PALATINO", "CONSTANTIA", "BOOK ANTIQUA")
    if not is_cover:
        for sh in page.shapes:
            txt = sh.text.strip()
            if sh.is_title or sh.is_picture or not txt:
                continue
            if not any(ch.isdigit() for ch in txt):
                continue
            faces = {f.upper() for f in (sh.fonts or set())}
            if faces and not any(sf in f for f in faces for sf in SERIF):
                add("tip", "numbers-flat",
                    f"「{txt[:16]}」里的数字与正文同字体，容易混在一起",
                    "调 ops.emphasis_numbers：数字换 Cambria/Times 并加粗（×1.12）", 2)
                break

    # --- R7i 版面预算：有空间就要用（用户 2026-12-07 指出）-----------------
    # 实测反例（demo2 p5）：正文两块 360pt 宽却没设字号，正文止于 y=288，
    # 下面 250pt 全空；示意图只有 260×250，右半页也空。检查只报了"太挤"，没报这个。
    if not is_cover and content:
        body_like = [sh for sh in content
                     if sh.text.strip() and not sh.is_title and not sh.is_picture
                     and not any(k in sh.name for k in ("-cap", "-note", "deco-"))]
        unset = [sh for sh in body_like if not sh.run_styles]
        if len(unset) >= 2:
            add("warn", "unset-body-size",
                f"{len(unset)} 个正文框没有显式字号（继承默认，通常偏小）",
                "正文显式设 20–24pt；框够宽就该放大，不要靠默认值", 5)
        if body_like:
            sizes = [sz for sh in body_like for sz, _c in sh.run_styles]
            text_lines = sum(len(sh.paragraphs) for sh in body_like)
            floor = 22.0 if text_lines <= 4 else 20.0   # 页面上字越少，越该放大
            if sizes and max(sizes) < floor:
                add("warn", "body-small-for-space",
                    f"正文最大只有 {max(sizes):g}pt（本页只有 {text_lines} 行，下限 {floor:g}pt）",
                    "把正文提到 20–24pt；字号是投影可读性的第一因素", 4)
        # 空带：内容宽度范围内，某一段竖直区间完全没有元素
        ys = sorted((sh.y / 12700.0, (sh.y + sh.cy) / 12700.0) for sh in content if sh.cy)
        if ys:
            gaps = []
            prev_bottom = ys[0][1]
            for top, bottom in ys[1:]:
                if top - prev_bottom >= 120:
                    gaps.append((prev_bottom, top))
                prev_bottom = max(prev_bottom, bottom)
            if gaps:
                g0 = gaps[0]
                add("warn", "empty-band",
                    f"y {g0[0]:.0f}–{g0[1]:.0f} 有 {g0[1] - g0[0]:.0f}pt 连续空带",
                    "把内容铺开（图放大、正文上提或补一条结论），不要留一条横贯的空白", 4)
        # 图太小：文本不挤但图占不到 15% 画布
        pic_area = sum((sh.cx / 12700.0) * (sh.cy / 12700.0)
                       for sh in content if sh.is_picture or "fig" in sh.name)
        if pic_area and pic_area < 0.15 * page.slide_w * page.slide_h / (12700.0 ** 2):
            add("tip", "figure-small",
                f"图只占画布 {pic_area / (page.slide_w * page.slide_h / 12700.0 ** 2):.0%}",
                "空间够就把图放大到 ≥15% 画布；示意图太小等于没图", 3)

    # --- R7g1 图表部件：标签里的 markdown 与"缩完太细"的轴线 ------------
    # 用户要求：坐标轴标签不许出现 markdown（k_s 这种下划线必须排成下标），
    # 且缩放后轴线不能细到看不见。
    for ci, part in enumerate(page.chart_parts, start=1):
        base = f"图表{ci}"
        for needle, rule_name, why in (
                ("_", "chart-markdown", "图表标签里有下划线（markdown/LaTeX 残留）"),
                ("^", "chart-markdown", "图表标签里有 ^ 号"),
                ("$", "chart-markdown", "图表标签里有 $ 号"),
                ("\\", "chart-markdown", "图表标签里有反斜杠命令残留")):
            if needle in part:
                add("warn", rule_name, f"{base} {why}",
                    "轴标签改成纯文本或真下标（Unicode/公式对象），不要写 k_s", 4)
                break
        if 'w="9525"' in part or 'w="6350"' in part:
            add("tip", "chart-axis-thin",
                f"{base} 的轴线只有 0.5–0.75pt",
                "轴线加权到 1.0–1.25pt：投影和缩放后 0.5pt 基本看不见", 2)

    # --- R7g0 空占位符：编辑视图里会显示"单击此处添加标题" ----------------
    for sh in page.shapes:
        if sh.is_placeholder and not sh.text.strip():
            add("warn", "empty-placeholder",
                f"本页有空占位符（{sh.name}），编辑时显示版式提示文字",
                "删掉空占位符（ops.strip_placeholders）；用文本框或填满它", 5)

    # --- R7g 数学格式错误（不是风格问题，是错的）-------------------------
    math_bad = {
        "literal-underscore": ("_", "下标写成了下划线字符，观众看到的是 a_b"),
        "literal-caret": ("^", "上标写成了 ^ 字符，观众看到的是 x^2"),
        "char-radical": ("√", "用字符 √ 代替根号：没有横线，不是根式"),
        "latex-residue": ("\frac", "LaTeX 命令漏在页面上"),
    }
    for sh in page.shapes:
        if sh.is_picture or not sh.text.strip():
            continue
        txt = sh.text
        for rule, (needle, why) in math_bad.items():
            if needle in txt:
                add("warn", rule, f"{why}（{sh.name}）",
                    "改成真上下标（ops.text_formula）或原生公式（OMML）", 6)
        if "\\sqrt" in txt or "$" in txt:
            add("warn", "latex-residue", f"LaTeX 残留（{sh.name}）",
                "改成原生公式或富文本上下标", 6)

    # 超大文本框：单行短文字却占了很宽的框（离线近似，精确判定要 COM）
    for sh in page.shapes:
        if sh.is_picture:
            continue
        txt = sh.text.strip()
        if not txt or len(txt) > 12 or "\n" in txt:
            continue
        if sh.paragraphs and len(sh.paragraphs) > 1:
            continue
        width_pt = sh.cx / 12700.0
        # 判据改成"文字实际宽度远小于框宽"：CJK 短标题本来就只有几个字，
        # 按字符数判会越短越报红（实测把标题逼到 13-18 字）。
        widest = max((sz for sz, _c in (sh.run_styles or [])), default=18.0)
        est_text_w = sum(1.0 if ord(ch) < 128 else 1.0 for ch in txt) * widest * 0.9
        if width_pt >= 240 and est_text_w * 2.5 < width_pt:
            add("warn", "textbox-oversized",
                f"「{txt}」只有 {len(txt)} 个字，却占了 {width_pt:.0f}pt 宽的框",
                "缩到文字大小（ops.fit_text）；大框会抢点击、拖乱邻居", 4)

    # --- R7f density band (pt(1).pptx: median 8 objects, 1 picture) --------
    # "恰到好处"在参考件里是可测的：每页 5–16 个对象、0–2 张图、每页 1–2 个装饰。
    # 区间外只提示，不当闸门——它是"值得看一眼"，不是"错"。
    if not is_cover:
        n_obj = len(content)
        if n_obj and n_obj < 6:
            add("tip", "density-low",
                f"本页只有 {n_obj} 个对象（参考件中位 8）",
                "补一个支撑元素：分隔线、结论条或一条数据；别留白板", 3)
        elif n_obj > 20:
            add("tip", "density-high",
                f"本页 {n_obj} 个对象（CUPT 报告页常见 10–20）",
                "拆页或合并装饰；对象多到这种程度，观众会找不到重点", 3)
        deco = [s for s in content
                if str(s.name).startswith("deco-")
                or (not s.text.strip() and not s.is_picture and s.kind == "sp")]
        if len(deco) > 3:
            add("tip", "deco-count",
                f"本页 {len(deco)} 个纯装饰形状（参考件通常 1–2）",
                "装饰只用来托住内容；超过 3 个就该合并或删掉", 2)

    # --- R8a even distribution (the real complaint, not emptiness) ---------
    # 用户原话："空白不是重点，关键是要对称、和谐、均匀，信息量是均匀的"。
    # 所以不看总覆盖率，而是把画布切 3×3，比较各区的"着墨量"是否悬殊。
    if len(content) >= 3 and page.slide_w and page.slide_h:
        zones = [[0.0] * 3 for _ in range(3)]
        for sh in content:
            x0, y0 = max(sh.x, 0), max(sh.y, 0)
            x1 = min(sh.x + sh.cx, page.slide_w)
            y1 = min(sh.y + sh.cy, page.slide_h)
            if x1 <= x0 or y1 <= y0:
                continue
            zx = min(int(x0 / page.slide_w * 3), 2)
            zy = min(int(y0 / page.slide_h * 3), 2)
            zones[zy][zx] += (x1 - x0) * (y1 - y0)
        area = (page.slide_w / 3) * (page.slide_h / 3)
        occ = [[v / area for v in row] for row in zones]
        filled = [v for row in occ for v in row if v > 0.04]
        empty = sum(1 for row in occ for v in row if v <= 0.04)
        if filled and empty <= 6:
            ratio = max(filled) / max(min(filled), 1e-6)
            low_ink = sum(filled) / max(len(filled), 1) < 0.18
            if ratio >= 4.0 and empty >= 3 and low_ink:
                add("warn", "uneven-layout",
                    f"信息集中在少数区域（最密 {max(filled):.0%} / 最疏 {min(filled):.0%}，"
                    f"{empty} 个区块空着）",
                    "把主元素放大、或把次要信息移到空的那一侧；读起来要么对齐成栏，要么均匀铺开", 6)
            elif ratio >= 4.0 and empty >= 3:
                add("tip", "sparse-zone",
                    f"{empty} 个区块接近空（最密 {max(filled):.0%} / 最疏 {min(filled):.0%}）",
                    "单栏版式允许留白；只要对齐成栏就不是问题", 3)

    # --- R8b picture resolution ------------------------------------------
    for s in page.shapes:
        if s.is_picture and s.px_width and s.cx > 0:
            dpi = s.px_width / (s.cx / EMU_PT / 72.0)
            if dpi < 130:
                add("warn", "low-dpi", f"图片有效分辨率约 {dpi:.0f} DPI（参考件下限 130）",
                    "换更高分辨率原图，或缩小它在页面上的尺寸", 8)
            elif dpi < 150:
                add("tip", "dpi-hint", f"图片约 {dpi:.0f} DPI（建议 ≥150）",
                    "投影放大后会发虚；能换图就换", 3)

    # --- R8c text volume (tutorial: <=200 chars per slide) ----------------
    if page.chars > 320:
        add("warn", "too-many-chars",
            f"本页约 {page.chars} 字，远超单页建议上限 200 字",
            "拆成两页，或把不念的句子删掉——幻灯片不是讲义", 8)
    elif page.chars > 200:
        add("tip", "chars-advice",
            f"本页约 {page.chars} 字（建议 ≤200）",
            "能把哪一句放到口播里？", 3)

    # --- R8d line spacing (tutorial: 0.9-1.5x) ---------------------------
    for ratio in page.line_spacings:
        if ratio < 0.85:
            add("warn", "line-spacing",
                f"行距 {ratio:g} 倍，正文会粘在一起",
                "调到 0.9~1.5 倍；0.7 倍是教程里的反面例子", 5)
        elif ratio > 1.6:
            add("tip", "line-spacing-loose",
                f"行距 {ratio:g} 倍，行与行散开，读者要跳着看",
                "1.0~1.3 倍通常最稳", 2)

    # --- R9 alignment -----------------------------------------------------
    edges = [(s.name, s.x) for s in content if s.text.strip()]
    if len(edges) >= 3:
        buckets: dict[int, list[float]] = {}
        for _n, x in edges:
            buckets.setdefault(round(x / (EMU_PT * 2)), []).append(x)
        stray_edges = [v[0] for v in buckets.values() if len(v) == 1]
        stray = len(stray_edges)
        spread = (max(stray_edges) - min(stray_edges)) / EMU_PT if stray_edges else 0
        # a few stray edges a couple of points apart is normal text placement;
        # only a real scatter (>=4 blocks, >=10pt apart) reads as misalignment
        if stray >= 4 and spread >= 10:
            add("tip", "weak-alignment", f"{stray} 个文本块的左边缘各自为政",
                "同组文本共用一条左基准线；参差的对齐比不对齐更显乱", 5)

    # --- R10 motion -------------------------------------------------------
    if page.anim_steps > 3:
        add("tip", "too-many-animations", f"{page.anim_steps} 步动画",
            "单页动画 ≤3 步；每多一步都在消耗观众的注意力", 4)
    if page.transition and "morph" not in page.transition and page.transition_ms > 1000:
        add("tip", "slow-transition", f"切换 {page.transition} 用了 "
            f"{page.transition_ms}ms", "普通切换 ≤1s；慢切换只在章节开场用", 3)

    penalty = sum(f.penalty for f in findings)
    return max(0, 100 - penalty), findings


# --------------------------------------------------------------------------- #
def main(argv: list[str] | None = None) -> int:
    _force_utf8_stdout()
    ap = argparse.ArgumentParser(description="Score deck typography/layout.")
    ap.add_argument("deck")
    ap.add_argument("--json")
    ap.add_argument("--md")
    ap.add_argument("--slide", type=int, help="score only this 1-based slide")
    ap.add_argument("--min-score", type=int, default=0,
                    help="exit 1 if any slide scores below this")
    ap.add_argument("--quiet", action="store_true")
    args = ap.parse_args(argv)

    path = Path(args.deck)
    if not path.is_file():
        print(f"ERROR: {path} not found", file=sys.stderr)
        return 2

    try:
        with zipfile.ZipFile(path) as zf:
            pres = etree.fromstring(zf.read("ppt/presentation.xml"))
            sz = pres.find(f"{{{P}}}sldSz")
            sw, sh = (_num(sz.get("cx")), _num(sz.get("cy"))) if sz is not None else (0, 0)
            parts = slide_order(zf)
            media = {n: zf.read(n) for n in zf.namelist() if n.startswith("ppt/media/")}
            pages = [read_page(zf, part, i, sw, sh, media)
                     for i, part in enumerate(parts, 1)]
    except (zipfile.BadZipFile, etree.XMLSyntaxError, KeyError) as exc:
        print(f"ERROR: cannot read {path}: {exc}", file=sys.stderr)
        return 2

    if args.slide:
        pages = [p for p in pages if p.index == args.slide]
        if not pages:
            print(f"ERROR: slide {args.slide} does not exist", file=sys.stderr)
            return 2

    results = []
    for page in pages:
        score, findings = score_page(page, is_cover=(page.index == 1))
        results.append({"slide": page.index, "score": score,
                        "findings": [f.__dict__ for f in findings]})

    below = [r for r in results if r["score"] < args.min_score]

    if not args.quiet:
        print(f"# 排版评分 · {path.name}\n")
        print("| 页 | 分数 | 主要问题 |")
        print("|---|---|---|")
        for r in results:
            worst = sorted(r["findings"], key=lambda f: -f["penalty"])[:2]
            msg = "；".join(f["rule"] for f in worst) if worst else "—"
            print(f"| {r['slide']} | {r['score']} | {msg} |")
        avg = sum(r["score"] for r in results) / max(len(results), 1)
        print(f"\n平均 {avg:.0f} 分（{len(results)} 页）")

        for r in results:
            if not r["findings"]:
                continue
            print(f"\n## 第 {r['slide']} 页 · {r['score']} 分")
            for f in sorted(r["findings"], key=lambda x: -x["penalty"]):
                print(f"- [{f['level']}] **{f['rule']}** {f['message']}")
                print(f"  - 建议：{f['advice']}")

    if args.json:
        Path(args.json).write_text(json.dumps(
            {"deck": path.name, "slides": results}, ensure_ascii=False, indent=2),
            encoding="utf-8")
        print(f"\njson: {args.json}")
    if args.md:
        lines = [f"# 排版评分 · {path.name}", "",
                 "| 页 | 分数 | 主要问题 |", "|---|---|---|"]
        for r in results:
            worst = sorted(r["findings"], key=lambda f: -f["penalty"])[:2]
            lines.append(f"| {r['slide']} | {r['score']} | "
                         f"{'；'.join(f['rule'] for f in worst) or '—'} |")
        Path(args.md).write_text("\n".join(lines) + "\n", encoding="utf-8")
        print(f"md:   {args.md}")

    return 1 if below else 0


if __name__ == "__main__":
    raise SystemExit(main())
