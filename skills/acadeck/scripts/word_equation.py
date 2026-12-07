#!/usr/bin/env python
"""Native PowerPoint equations through **real** Word -- no XML editing.

Measured 2026-12-06:

* ``Word.Application`` is **hijacked by WPS** on this machine: the ProgID
  resolves to ``D:\\Program Files\\Kingsoft\\WPS Office\\...`` and reports itself
  as "Microsoft Word 14.0". Its ``OMaths`` is a stub -- ``BuildUp`` does nothing,
  the maths zone stays "在此处键入公式。", and the clipboard gets WPS flavours.
* The genuine Word 16 (``...\\Microsoft Office\\Root\\Office16``) builds the
  equation properly: ``BuildUp`` converts the linear form, and the clipboard
  carries the ``MathML`` / ``MathML Presentation`` flavours.
* Pasting that into a PowerPoint text frame yields **real OMML**
  (``<m:oMath>`` in the slide XML), i.e. an editable, searchable equation.

So the route is: bind real Word -> build -> copy -> paste. ``inject_omml.py``
(XML surgery) is now the fallback, not the default.

Linear syntax Word understands inside a maths zone: ``\\pi``, ``\\sqrt(...)``,
``\\sqrt[...]``, ``a/b``, ``x^2``, ``x_1``, ``\\alpha`` ... plus ``BuildUp``.

    from word_equation import real_word, build_and_copy
    word = real_word()   # office_bind: raises unless Path says Microsoft Office
    build_and_copy(word, r"T=2\\pi\\sqrt(L/g)")

Exit codes for the CLI: 0 ok, 2 Word unavailable, 3 build failed.
"""
from __future__ import annotations

import argparse
import sys
import time
from typing import Any, Optional


def _force_utf8() -> None:
    for stream in (sys.stdout, sys.stderr):
        enc = (getattr(stream, "encoding", "") or "").lower().replace("-", "")
        if enc != "utf8":
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")  # type: ignore[union-attr]
            except (AttributeError, ValueError):
                pass


def real_word(*, launch: bool = True, timeout: float = 40.0,
              on_info: Optional[dict] = None) -> Any:
    """Return a genuine Microsoft Word Application, or raise ``RuntimeError``.

    Delegates to :func:`office_bind.bind_word`: the only trustworthy identity
    check is ``Application.Path``.  ``Dispatch("Word.Application")`` is not
    enough -- WPS answers to that ProgID (and to ``Word.Application.16``) with
    ``Name="Microsoft Word"`` / ``Version="14.0"`` while ``Path`` points at
    ``Kingsoft``, so trusting the name drives a Word whose ``OMaths.BuildUp`` is
    a stub.  ``office_bind`` binds the running server through the ROT (or starts
    the genuine Office16 executable) and rejects anything outside Microsoft
    Office.
    """
    from office_bind import BindError, bind_word

    try:
        return bind_word(launch=launch, timeout=timeout, on_info=on_info)
    except BindError as exc:
        raise RuntimeError(str(exc)) from exc


# --- LaTeX -> Word 线性形式 -------------------------------------------------
# 实测：往公式区里**程序化写入**反斜杠命令（\pi、\sqrt）会被丢弃，公式区留空。
# 自动更正只对"打字"生效。所以先转成 Word 认的线性形式：π、√(…)、x^2、a_b。
_GREEK = {
    "alpha": "α", "beta": "β", "gamma": "γ", "delta": "δ", "epsilon": "ε",
    "zeta": "ζ", "eta": "η", "theta": "θ", "iota": "ι", "kappa": "κ",
    "lambda": "λ", "mu": "μ", "nu": "ν", "xi": "ξ", "pi": "π", "rho": "ρ",
    "sigma": "σ", "tau": "τ", "upsilon": "υ", "phi": "φ", "chi": "χ",
    "psi": "ψ", "omega": "ω", "Gamma": "Γ", "Delta": "Δ", "Theta": "Θ",
    "Lambda": "Λ", "Xi": "Ξ", "Pi": "Π", "Sigma": "Σ", "Phi": "Φ",
    "Psi": "Ψ", "Omega": "Ω",
}
_SYMBOL = {
    "times": "×", "cdot": "·", "pm": "±", "mp": "∓", "le": "≤", "leq": "≤",
    "ge": "≥", "geq": "≥", "ne": "≠", "neq": "≠", "approx": "≈", "infty": "∞",
    "sum": "∑", "int": "∫", "partial": "∂", "nabla": "∇", "propto": "∝",
    "rightarrow": "→", "to": "→", "leftarrow": "←", "degree": "°",
}


def latex_to_linear(latex: str) -> str:
    """Convert a practical LaTeX subset to the linear form Word's maths zone takes."""
    import re
    out = latex.strip().strip("$")
    out = re.sub(r"\\frac\{([^{}]*)\}\{([^{}]*)\}", r"(\1)/(\2)", out)
    out = re.sub(r"\\dfrac\{([^{}]*)\}\{([^{}]*)\}", r"(\1)/(\2)", out)
    out = re.sub(r"\\sqrt\[([^{}]*)\]\{([^{}]*)\}", r"\2^(1/\1)", out)
    out = re.sub(r"\\sqrt\{([^{}]*)\}", r"√(\1)", out)
    out = re.sub(r"\\sqrt\s*\(([^()]*)\)", r"√(\1)", out)
    out = re.sub(r"\\text\{([^{}]*)\}", r"\1", out)
    out = re.sub(r"\\mathrm\{([^{}]*)\}", r"\1", out)
    out = out.replace("\\left", "").replace("\\right", "")
    for name, ch in _SYMBOL.items():
        out = re.sub(r"\\" + name + r"\b", ch, out)
    for name, ch in _GREEK.items():
        out = re.sub(r"\\" + name + r"\b", ch, out)
    out = out.replace("\\,", " ").replace("\\ ", " ").replace("\\!", "")
    return out


def build_and_copy(word: Any, linear: str, *, close_doc: bool = True) -> None:
    """Type the linear form into a maths zone, build it up, copy to clipboard.

    Order matters: ``OMaths.Add`` on a range that already holds text **wipes it**
    in WPS and produces an odd empty zone in Word; adding the zone first and then
    filling ``OMaths(1).Range.Text`` works in both.
    """
    doc = word.Documents.Add()
    try:
        # 顺序是关键，而且真假 Word 相反（都实测过）：
        #   真 Word 16：先写文字 → OMaths.Add(该范围) → BuildUp  （反过来会得到空公式区）
        #   WPS 冒充的 Word：先 Add 空区 → 再写 .Range.Text
        rng = doc.Range()
        rng.Text = latex_to_linear(linear)
        doc.OMaths.Add(rng)
        doc.OMaths(1).BuildUp()
        doc.OMaths(1).Range.Copy()
        time.sleep(0.6)                          # let the clipboard settle
    finally:
        if close_doc:
            try:
                doc.Close(False)
            except Exception:                    # noqa: BLE001
                pass


def paste_into(shape: Any) -> bool:
    """Paste the clipboard equation into a text frame (keeps it as OMML)."""
    for target in (lambda: shape.TextFrame2.TextRange.Paste(),
                   lambda: shape.TextFrame.TextRange.Paste()):
        try:
            target()
            return True
        except Exception:                        # noqa: BLE001
            continue
    return False


def self_test(linear: str = r"T=2\pi\sqrt(L/g)") -> int:
    _force_utf8()
    info: dict = {}
    try:
        word = real_word(on_info=info)
    except Exception as exc:                     # noqa: BLE001
        print(f"Word unavailable: {exc}", file=sys.stderr)
        return 2
    # Read Path *before* quitting: after Quit() the COM object is gone and even
    # reading .Path raises RPC_S_SERVER_UNAVAILABLE (measured).
    word_path = str(getattr(word, "Path", "?"))
    try:
        build_and_copy(word, linear)
    except Exception as exc:                     # noqa: BLE001
        print(f"build failed: {exc}", file=sys.stderr)
        return 3
    finally:
        # 纪律：夹具不能留下一个 Word 进程（只有本进程启动的才关；用户开着的
        # Word 可能有未保存内容，绝不代关）。Word 的 Quit 是异步的，quit_app
        # 会等它真的退出。
        if info.get("launched"):
            from office_bind import quit_app
            quit_app(word, pid=info.get("pid"))
    print(f"equation copied from {word_path}")
    return 0


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description="Build a native equation and copy it.")
    ap.add_argument("--linear", default=r"T=2\pi\sqrt(L/g)")
    args = ap.parse_args(argv)
    return self_test(args.linear)


if __name__ == "__main__":
    raise SystemExit(main())
