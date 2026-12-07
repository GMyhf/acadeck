#!/usr/bin/env python
"""LaTeX -> OMML (Office Math) converter for PPTX formulas.

Why this exists
---------------
Putting markdown/plain text into a PowerPoint text box destroys superscripts,
fractions and integrals. Rendering LaTeX to a PNG makes the formula
uneditable. The only correct answer is a *native* OMML equation object.

Pipeline::

    LaTeX --latex2mathml--> MathML --MML2OMML.XSL--> OMML --> <a14:m> in <a:p>

``MML2OMML.XSL`` ships with Microsoft Office and produces exactly what
PowerPoint itself writes, so the result is native and editable.

Usage
-----
    python latex_to_omml.py --latex '\\lambda = \\frac{2d\\sin\\theta}{n}'
    python latex_to_omml.py --latex '...' --wrap-pptx          # a14:m fragment
    python latex_to_omml.py --json formulas.json --out-dir omml/
    python latex_to_omml.py --self-test

Exit codes: 0 ok, 1 validation failed, 2 usage/environment error.

Dependencies: lxml, latex2mathml (pip), Microsoft Office (for the XSL).
"""
from __future__ import annotations

import argparse
import json
import os
import sys
from pathlib import Path

# --- namespace constants (exactly what PowerPoint writes) -------------------
NS_M = "http://schemas.openxmlformats.org/officeDocument/2006/math"
NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_A14 = "http://schemas.microsoft.com/office/drawing/2010/main"

XSL_CANDIDATES = [
    r"C:\Program Files\Microsoft Office\root\Office16\MML2OMML.XSL",
    r"C:\Program Files (x86)\Microsoft Office\root\Office16\MML2OMML.XSL",
    r"C:\Program Files\Microsoft Office\Office16\MML2OMML.XSL",
    r"C:\Program Files\Microsoft Office\root\Office15\MML2OMML.XSL",
    r"C:\Program Files\Microsoft Office\Office15\MML2OMML.XSL",
]

# Run properties PowerPoint uses for equations.
CAMBIA_MATH_PANOSE = "02040503050406030204"


def find_xsl() -> Path | None:
    """Locate Microsoft Office's MathML->OMML stylesheet."""
    env = os.environ.get("MML2OMML_XSL")
    if env and Path(env).is_file():
        return Path(env)
    for cand in XSL_CANDIDATES:
        p = Path(cand)
        if p.is_file():
            return p
    # last resort: shallow search under Program Files\Microsoft Office
    root = Path(r"C:\Program Files\Microsoft Office")
    if root.is_dir():
        for hit in root.glob("**/MML2OMML.XSL"):
            return hit
    return None


def latex_to_omml(latex: str, xsl_path: Path) -> "lxml.etree._Element":
    """Convert a LaTeX snippet to an ``m:oMath`` element.

    Raises RuntimeError if latex2mathml or lxml is missing, or if the
    transform produces something that is not an m:oMath.
    """
    from lxml import etree
    import latex2mathml.converter as conv

    mathml = conv.convert(latex)
    if not mathml:
        raise RuntimeError(f"latex2mathml produced nothing for: {latex!r}")

    transform = etree.XSLT(etree.parse(str(xsl_path)))
    try:
        mathml_doc = etree.fromstring(mathml.encode("utf-8"))
    except etree.XMLSyntaxError as exc:  # pragma: no cover - upstream bug
        raise RuntimeError(f"latex2mathml emitted invalid XML: {exc}") from exc

    result = transform(mathml_doc)
    root = result.getroot()
    if root is None:
        raise RuntimeError(f"XSLT produced no root element for: {latex!r}")

    # The stylesheet may return a bare m:oMath or an m:oMathPara wrapper.
    if etree.QName(root).localname not in ("oMath", "oMathPara"):
        raise RuntimeError(
            f"XSLT produced <{etree.QName(root).localname}> instead of m:oMath; "
            f"the MathML may be unsupported: {latex!r}"
        )
    return root


def apply_run_properties(
    omml: "lxml.etree._Element",
    bold: bool = False,
    italic: bool = True,
) -> None:
    """Inject ``<a:rPr>`` with Cambria Math into every ``m:r`` lacking one.

    PowerPoint stores the equation font per-run; without this the formula may
    fall back to the theme font and lose glyphs (integrals, Greek letters).
    """
    from lxml import etree

    for run in omml.iter(f"{{{NS_M}}}r"):
        if run.find(f"{{{NS_A}}}rPr") is not None:
            continue
        rpr = etree.SubElement(run, f"{{{NS_A}}}rPr")
        rpr.set("lang", "en-US")
        rpr.set("altLang", "zh-CN")
        if bold:
            rpr.set("b", "1")
        if italic:
            rpr.set("i", "1")
        latin = etree.SubElement(rpr, f"{{{NS_A}}}latin")
        latin.set("typeface", "Cambria Math")
        latin.set("panose", CAMBIA_MATH_PANOSE)
        latin.set("pitchFamily", "18")
        latin.set("charset", "0")
        cs = etree.SubElement(rpr, f"{{{NS_A}}}cs")
        cs.set("typeface", "Cambria Math")
        cs.set("panose", CAMBIA_MATH_PANOSE)
        cs.set("charset", "0")
        # keep a:rPr as the first child, as PowerPoint does
        run.remove(rpr)
        run.insert(0, rpr)


def wrap_for_pptx(omml: "lxml.etree._Element", centered: bool = True) -> str:
    """Wrap an ``m:oMath`` in the ``<a14:m>`` / ``m:oMathPara`` shape PPTX needs.

    Matches the reference deck's structure::

        <a:p><a:pPr algn="l"/>
          <a14:m><m:oMathPara><m:oMathParaPr><m:jc m:val="centerGroup"/>...
    """
    from lxml import etree

    m = f"{{{NS_M}}}"
    a14 = f"{{{NS_A14}}}"

    omml = etree.fromstring(etree.tostring(omml))  # detach / copy

    para = etree.Element(f"{m}oMathPara", nsmap={"m": NS_M})
    ppr = etree.SubElement(para, f"{m}oMathParaPr")
    jc = etree.SubElement(ppr, f"{m}jc")
    jc.set(f"{m}val", "centerGroup" if centered else "left")
    para.append(omml)

    # Declare "a" here so descendant a:rPr reuses the same prefix instead of
    # being serialised as ns0:rPr.
    holder = etree.Element(f"{a14}m", nsmap={"a14": NS_A14, "m": NS_M, "a": NS_A})
    holder.append(para)
    # Collapse the auto-generated ns0/ns1 declarations created when a:rPr was
    # injected into a tree that had no "a" mapping.
    etree.cleanup_namespaces(holder)
    return etree.tostring(holder, encoding="unicode")


def self_test(verbose: bool = True) -> int:
    """Run structural assertions that do not need PowerPoint."""
    from lxml import etree

    xsl = find_xsl()
    if xsl is None:
        print("FAIL: MML2OMML.XSL not found (is Microsoft Office installed?)")
        return 2

    cases = [
        (r"\frac{a}{b}", "f"),
        (r"\lambda = \frac{2d\sin\theta}{n}", "f"),
        (r"\int_0^1 f(x)\,dx", "nary"),
        (r"x^2", "sSup"),
        (r"x_i", "sSub"),
        (r"x_i^2", "sSubSup"),
        (r"\sqrt{\alpha}", "rad"),
        (r"\sum_{n=1}^{\infty} \frac{1}{n^2}", "nary"),
    ]
    failures = 0
    for latex, expect in cases:
        try:
            omml = latex_to_omml(latex, xsl)
            apply_run_properties(omml)
            frag = wrap_for_pptx(omml)
            etree.fromstring(frag)  # must be well-formed
            local = {etree.QName(e).localname for e in omml.iter()}
            ok = expect in local
            if verbose:
                print(f"{'ok  ' if ok else 'FAIL'} {latex!r:44s} expect m:{expect} "
                      f"{'found' if ok else 'MISSING'}")
            if not ok:
                failures += 1
        except Exception as exc:  # noqa: BLE001 - report and continue
            failures += 1
            if verbose:
                print(f"FAIL {latex!r}: {exc}")

    print(f"\n{len(cases) - failures}/{len(cases)} cases passed (xsl={xsl})")
    return 0 if failures == 0 else 1


def _force_utf8_stdout() -> None:
    """Make stdout/stderr UTF-8 regardless of the Windows console code page.

    Equations contain Greek letters and math symbols; a cp936 console would
    mangle them and break any downstream pipe.
    """
    for stream in (sys.stdout, sys.stderr):
        enc = (getattr(stream, "encoding", "") or "").lower().replace("-", "")
        if enc != "utf8":
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")  # type: ignore[union-attr]
            except (AttributeError, ValueError):  # pragma: no cover
                pass


def main(argv: list[str] | None = None) -> int:
    _force_utf8_stdout()
    ap = argparse.ArgumentParser(
        description="Convert LaTeX to native OMML for PowerPoint equations."
    )
    ap.add_argument("--latex", help="single LaTeX expression")
    ap.add_argument("--json", help="batch file: [{id, latex}, ...]")
    ap.add_argument("--out-dir", help="write one .omml.xml per formula here")
    ap.add_argument("--wrap-pptx", action="store_true",
                    help="emit the <a14:m> fragment instead of bare m:oMath")
    ap.add_argument("--left", action="store_true", help="left-align (default centered)")
    ap.add_argument("--no-italic", action="store_true")
    ap.add_argument("--bold", action="store_true")
    ap.add_argument("--self-test", action="store_true")
    args = ap.parse_args(argv)

    if args.self_test:
        return self_test()

    if not args.latex and not args.json:
        ap.print_help()
        return 2

    xsl = find_xsl()
    if xsl is None:
        print("ERROR: MML2OMML.XSL not found. Set MML2OMML_XSL or install Office.",
              file=sys.stderr)
        return 2

    from lxml import etree

    def convert_one(latex: str) -> str:
        omml = latex_to_omml(latex, xsl)  # type: ignore[arg-type]
        apply_run_properties(omml, bold=args.bold, italic=not args.no_italic)
        if args.wrap_pptx:
            return wrap_for_pptx(omml, centered=not args.left)
        return etree.tostring(omml, encoding="unicode")

    try:
        if args.latex:
            print(convert_one(args.latex))
            return 0

        items = json.loads(Path(args.json).read_text(encoding="utf-8"))
        if isinstance(items, dict):
            items = items.get("formulas", [])
        out_dir = Path(args.out_dir) if args.out_dir else None
        if out_dir:
            out_dir.mkdir(parents=True, exist_ok=True)
        index = []
        for item in items:
            fid, latex = item["id"], item["latex"]
            frag = convert_one(latex)
            if out_dir:
                path = out_dir / f"{fid}.omml.xml"
                path.write_text(frag, encoding="utf-8")
                index.append({"id": fid, "latex": latex, "omml": str(path)})
                print(f"{fid}\t{path}")
            else:
                print(f"<!-- {fid} -->\n{frag}")
        if out_dir:
            (out_dir / "_index.json").write_text(
                json.dumps({"formulas": index}, ensure_ascii=False, indent=2),
                encoding="utf-8",
            )
        return 0
    except Exception as exc:  # noqa: BLE001
        print(f"ERROR: {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
