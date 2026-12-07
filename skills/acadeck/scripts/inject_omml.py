#!/usr/bin/env python
"""Inject a native OMML equation into an existing PPTX shape.

S5 wants formulas that are (a) rendered correctly and (b) still editable.
That rules out text boxes with markdown and screenshots alike. This tool
rewrites a shape's text body into a native ``a14:m`` equation, keeping the
shape itself intact, and sets the two properties PowerPoint relies on:

    <a:bodyPr wrap="none" ...><a:spAutoFit/></a:bodyPr>

``wrap="none"`` stops long equations from being line-broken at the frame edge;
``spAutoFit`` grows the frame so the equation is not clipped.

Target selection
----------------
``--shape-id``  the numeric ``p:cNvPr/@id`` of the target shape
``--shape-name`` its ``p:cNvPr/@name`` (exact match)
``--marker``    replace a text box whose text is exactly this marker
               (handy for a deck template with ``[[EQ1]]`` placeholders)

Usage
-----
    python inject_omml.py deck.pptx --slide 15 --shape-name "公式 1" \\
        --latex '\\lambda = \\frac{2d\\sin\\theta}{n}' -o out.pptx
    python inject_omml.py deck.pptx --json formulas.json -o out.pptx

Exit codes: 0 ok, 1 target not found / conversion failed, 2 bad input.
"""
from __future__ import annotations

import argparse
import json
import shutil
import sys
import tempfile
import zipfile
from pathlib import Path

from lxml import etree

sys.path.insert(0, str(Path(__file__).resolve().parent))
from latex_to_omml import apply_run_properties, find_xsl, latex_to_omml, wrap_for_pptx  # noqa: E402

NS = {
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
}
A = NS["a"]
P = NS["p"]
MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"


def _force_utf8_stdout() -> None:
    for stream in (sys.stdout, sys.stderr):
        enc = (getattr(stream, "encoding", "") or "").lower().replace("-", "")
        if enc != "utf8":
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")  # type: ignore[union-attr]
            except (AttributeError, ValueError):
                pass


def ordered_slides(zf: zipfile.ZipFile) -> list[str]:
    root = etree.fromstring(zf.read("ppt/presentation.xml"))
    lst = root.find("p:sldIdLst", NS)
    rels = etree.fromstring(zf.read("ppt/_rels/presentation.xml.rels"))
    R = "{http://schemas.openxmlformats.org/package/2006/relationships}Relationship"
    rid_to_target = {r.get("Id"): r.get("Target", "") for r in rels.findall(R)}
    out: list[str] = []
    if lst is None:
        return out
    for sld in lst:
        rid = sld.get(f"{{{NS['r']}}}id")
        tgt = rid_to_target.get(rid, "")
        if not tgt:
            continue
        part = "ppt/" + tgt.lstrip("/") if tgt.startswith("slides/") else tgt.replace("../", "ppt/")
        if part in zf.namelist():
            out.append(part)
    return out


def shape_text(shape) -> str:
    return "".join(t.text or "" for t in shape.iter(f"{{{A}}}t")).strip()


def find_shape(slide_root, *, shape_id: str | None, shape_name: str | None,
               marker: str | None):
    for sp in slide_root.iter(f"{{{P}}}sp"):
        c_nv = sp.find(f"{{{P}}}nvSpPr/{{{P}}}cNvPr")
        if c_nv is None:
            continue
        if shape_id and c_nv.get("id") == str(shape_id):
            return sp
        if shape_name and c_nv.get("name") == shape_name:
            return sp
        if marker and shape_text(sp) == marker.strip():
            return sp
    return None


def set_body_pr(shape) -> None:
    """Apply wrap=\"none\" + spAutoFit so the equation is neither wrapped nor clipped."""
    body_pr = shape.find(f".//{{{P}}}txBody/{{{A}}}bodyPr")
    if body_pr is None:
        tx = shape.find(f"{{{P}}}txBody")
        if tx is None:
            return
        body_pr = etree.SubElement(tx, f"{{{A}}}bodyPr")
        tx.remove(body_pr)
        tx.insert(0, body_pr)
    body_pr.set("wrap", "none")
    body_pr.set("rtlCol", "0")
    for tag in ("spAutoFit", "normAutofit", "noAutofit"):
        for old in body_pr.findall(f"{{{A}}}{tag}"):
            body_pr.remove(old)
    etree.SubElement(body_pr, f"{{{A}}}spAutoFit")


GREEK = {
    "alpha": "α", "beta": "β", "gamma": "γ", "delta": "δ", "epsilon": "ε",
    "varepsilon": "ε", "zeta": "ζ", "eta": "η", "theta": "θ", "vartheta": "ϑ",
    "iota": "ι", "kappa": "κ", "lambda": "λ", "mu": "μ", "nu": "ν", "xi": "ξ",
    "pi": "π", "rho": "ρ", "sigma": "σ", "tau": "τ", "upsilon": "υ",
    "phi": "φ", "varphi": "φ", "chi": "χ", "psi": "ψ", "omega": "ω",
    "Gamma": "Γ", "Delta": "Δ", "Theta": "Θ", "Lambda": "Λ", "Xi": "Ξ",
    "Pi": "Π", "Sigma": "Σ", "Phi": "Φ", "Psi": "Ψ", "Omega": "Ω",
    "infty": "∞", "partial": "∂", "nabla": "∇", "approx": "≈", "neq": "≠",
    "leq": "≤", "geq": "≥", "times": "×", "cdot": "·", "pm": "±",
    "rightarrow": "→", "sum": "Σ", "int": "∫", "sqrt": "√", "circ": "°",
}


def latex_to_plain(latex: str) -> str:
    """Best-effort plain-text rendering for the ``mc:Fallback`` branch.

    PowerPoint stores every equation shape twice: ``mc:Choice`` with the native
    OMML, and ``mc:Fallback`` with readable text for older consumers (and for
    PDF converters that ignore the math extension). If only Choice is updated
    the fallback keeps showing the previous formula, so both must be written.
    """
    import re

    text = latex
    text = re.sub(r"\\frac\{([^{}]*)\}\{([^{}]*)\}", r"(\1)/(\2)", text)
    text = re.sub(r"\\sqrt\{([^{}]*)\}", r"sqrt(\1)", text)
    for name, sym in sorted(GREEK.items(), key=lambda kv: -len(kv[0])):
        text = text.replace("\\" + name, sym)
    text = re.sub(r"\\(?:left|right|,|;|!|quad|qquad|mathrm|text|mathbf|mathit)", "", text)
    text = re.sub(r"[_^]\{([^{}]*)\}", r"\1", text)
    text = re.sub(r"[_^](\\?[A-Za-z0-9])", r"\1", text)
    text = text.replace("{", "").replace("}", "").replace("\\", "")
    return re.sub(r"\s+", " ", text).strip()


def _sibling_fallback(shape):
    """Return the mc:Fallback counterpart of *shape*, if the shape is wrapped.

    The shape's parent is the ``mc:Choice`` branch, not the AlternateContent
    element itself, so one more level has to be climbed.
    """
    parent = shape.getparent()
    if parent is None:
        return None
    ac = parent if etree.QName(parent).localname == "AlternateContent" else parent.getparent()
    if ac is None or etree.QName(ac).localname != "AlternateContent":
        return None
    fb = ac.find(f"{{{MC}}}Fallback")
    if fb is None:
        return None
    for cand in fb.iter():
        if etree.QName(cand).localname in ("sp", "pic", "graphicFrame"):
            return cand
    return None


def set_plain_text(shape, text: str) -> None:
    """Replace a shape's paragraphs with one plain paragraph of *text*."""
    tx = shape.find(f"{{{P}}}txBody")
    if tx is None:
        return
    for child in list(tx):
        if etree.QName(child).localname == "p":
            tx.remove(child)
    para = etree.SubElement(tx, f"{{{A}}}p")
    etree.SubElement(para, f"{{{A}}}pPr").set("algn", "l")
    run = etree.SubElement(para, f"{{{A}}}r")
    rpr = etree.SubElement(run, f"{{{A}}}rPr")
    rpr.set("lang", "en-US")
    rpr.set("altLang", "zh-CN")
    etree.SubElement(rpr, f"{{{A}}}latin").set("typeface", "Cambria Math")
    t = etree.SubElement(run, f"{{{A}}}t")
    t.text = text


def replace_body_with_equation(shape, fragment_xml: str, latex_plain: str = "") -> None:
    """Swap every paragraph of the shape for one paragraph holding the equation."""
    tx = shape.find(f"{{{P}}}txBody")
    if tx is None:
        raise RuntimeError("target shape has no txBody")

    for child in list(tx):
        if etree.QName(child).localname == "p":
            tx.remove(child)

    xsl = find_xsl()  # not needed here, but keeps the failure mode consistent
    if xsl is None:  # pragma: no cover
        raise RuntimeError("MML2OMML.XSL not found")

    # The fragment is <a14:m>...</a14:m>; it must sit inside an <a:p>.
    wrapper = etree.fromstring(
        f'<a:p xmlns:a="{A}" xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main"'
        f' xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">'
        f'<a:pPr algn="l"/></a:p>'
    )
    frag = etree.fromstring(fragment_xml.encode("utf-8"))
    wrapper.append(frag)
    tx.append(wrapper)
    set_body_pr(shape)

    fallback = _sibling_fallback(shape)
    if fallback is not None:
        set_plain_text(fallback, latex_plain)


def rewrite_part(src: Path, dst: Path, part: str, new_bytes: bytes) -> None:
    """Copy the package, replacing exactly one part."""
    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = new_bytes if item.filename == part else zin.read(item.filename)
            zout.writestr(item, data)


def build_fragment(latex: str, bold: bool, italic: bool) -> str:
    xsl = find_xsl()
    if xsl is None:
        raise RuntimeError("MML2OMML.XSL not found; cannot build native equations")
    omml = latex_to_omml(latex, xsl)  # type: ignore[arg-type]
    apply_run_properties(omml, bold=bold, italic=italic)
    return wrap_for_pptx(omml, centered=False)


def main(argv: list[str] | None = None) -> int:
    _force_utf8_stdout()
    ap = argparse.ArgumentParser(description="Inject native OMML equations into a PPTX.")
    ap.add_argument("deck")
    ap.add_argument("-o", "--output", required=True)
    ap.add_argument("--slide", type=int, help="1-based physical slide index")
    ap.add_argument("--shape-id")
    ap.add_argument("--shape-name")
    ap.add_argument("--marker", help="replace a text box whose text equals this")
    ap.add_argument("--latex")
    ap.add_argument("--json", help="batch: [{slide, shape_id|shape_name|marker, latex}]")
    ap.add_argument("--bold", action="store_true")
    ap.add_argument("--no-italic", action="store_true")
    ap.add_argument("--verify", action="store_true",
                    help="注入后用 PowerPoint 回开一次，确认文件能打开（推荐）")
    args = ap.parse_args(argv)
    if args.latex and not (args.slide or args.shape_id or args.shape_name or args.marker):
        print("ERROR: --latex 需要同时给 --slide（或 --marker/--shape-name）来定位公式；"
              "只给 --latex 无法知道注入到哪一页。", file=sys.stderr)
        return 2

    src = Path(args.deck)
    dst = Path(args.output)
    if not src.is_file():
        print(f"ERROR: {src} not found", file=sys.stderr)
        return 2

    jobs: list[dict] = []
    if args.json:
        jobs = json.loads(Path(args.json).read_text(encoding="utf-8"))
        if isinstance(jobs, dict):
            jobs = jobs.get("formulas", [])
    elif args.latex and args.slide:
        jobs = [{"slide": args.slide, "latex": args.latex,
                 "shape_id": args.shape_id, "shape_name": args.shape_name,
                 "marker": args.marker}]
    else:
        ap.print_help()
        return 2

    # group by slide so one slide is rewritten once
    by_slide: dict[int, list[dict]] = {}
    for job in jobs:
        by_slide.setdefault(int(job["slide"]), []).append(job)

    with zipfile.ZipFile(src) as zf:
        parts = ordered_slides(zf)
        if not parts:
            print("ERROR: cannot determine slide order", file=sys.stderr)
            return 2

        work = Path(tempfile.mkdtemp(prefix="inject_omml_"))
        current = src
        for slide_no, slide_jobs in sorted(by_slide.items()):
            if not (1 <= slide_no <= len(parts)):
                print(f"ERROR: slide {slide_no} out of range 1..{len(parts)}", file=sys.stderr)
                return 2
            part = parts[slide_no - 1]
            with zipfile.ZipFile(current) as z:
                root = etree.fromstring(z.read(part))

            for job in slide_jobs:
                shape = find_shape(root,
                                   shape_id=job.get("shape_id"),
                                   shape_name=job.get("shape_name"),
                                   marker=job.get("marker"))
                if shape is None:
                    print(f"ERROR: slide {slide_no}: target shape not found "
                          f"({job.get('shape_id') or job.get('shape_name') or job.get('marker')!r})",
                          file=sys.stderr)
                    return 1
                frag = build_fragment(job["latex"], args.bold, not args.no_italic)
                replace_body_with_equation(shape, frag, latex_to_plain(job["latex"]))
                print(f"slide {slide_no}: injected {job['latex'][:50]!r}")

            xml_bytes = etree.tostring(root, xml_declaration=True,
                                       encoding="UTF-8", standalone=True)
            tmp_out = work / f"step_{slide_no}.pptx"
            rewrite_part(current, tmp_out, part, xml_bytes)
            current = tmp_out

        shutil.copyfile(current, dst)

    print(f"written: {dst}")

    if getattr(args, "verify", False):
        # 实测：某些 PowerPoint 版本打开注入后的 deck 会 DISP_E_EXCEPTION。
        # 写文件成功 ≠ 文件能用，所以注入后必须回开一次。
        try:
            import sys as _sys
            _sys.path.insert(0, str(Path(__file__).resolve().parent))
            from ppt_driver import PowerPointDriver
            with PowerPointDriver() as drv:
                pres = drv.open(str(dst))
                try:
                    n = int(pres.Slides.Count)
                finally:
                    drv.close(pres)
            print(f"verify: opens OK ({n} slides)")
        except Exception as exc:                 # noqa: BLE001
            print(f"verify: FAILED to open injected deck: {exc}", file=sys.stderr)
            print("建议退回 ops.text_formula()（富文本真上下标），"
                  "并在交付说明里写明公式不可搜索。", file=sys.stderr)
            return 3
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
