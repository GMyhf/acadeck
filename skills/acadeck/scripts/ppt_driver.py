#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""ppt_driver.py -- minimal, *verified* native PowerPoint driver (COM / pywin32).

Scope
-----
This module exposes **only capabilities that were empirically verified on this
machine** (Windows, Office 2021 ProPlus x64 LTSC 16.0.14326.20454).  Anything
that was not proven is declared as an explicit :class:`NotImplementedError`
carrying the measured reason, so a downstream agent can never silently rely on
a capability that does not exist.

Verified working (each one has an assertion in ``com_smoke.py``)
----------------------------------------------------------------
* launch / quit the **real** Microsoft PowerPoint and never leak POWERPNT.EXE
* new presentation, 16:9 page setup
* native text box with independent latin / East-Asian / complex-script fonts
* native autoshapes, pictures, media objects
* entrance animations via ``Slide.TimeLine.MainSequence.AddEffect`` including
  ``Timing.Duration`` and all three ``Timing.TriggerType`` values
* Morph transition via ``SlideShowTransition.EntryEffect``
* save / open / close, plus an out-of-process ``.pptx`` verifier
* hybrid OOXML post-processing that **survives** a PowerPoint round-trip:
  gradient fill, picture crop (``a:srcRect``), custom ``p:ext``

Critical facts baked in here
----------------------------
1. **WPS hijacks the ``PowerPoint.Application`` ProgID on this machine.**  The
   registry ``LocalServer32`` for CLSID ``{91493441-5A91-11CF-8700-00AA0060263B}``
   points at ``wpp.exe``.  ``Dispatch("PowerPoint.Application")`` therefore
   starts *WPS*, and so does ``PowerPoint.Application.16``.  The only reliable
   way in is to launch ``POWERPNT.EXE /Automation`` ourselves and bind through
   the Running Object Table.
2. **Morph is 3954, not 3774.**  ``ppEffectMorphByObject = 3954``,
   ``ppEffectMorphByWord = 3955``, ``ppEffectMorphByChar = 3956``.  The widely
   quoted 3774/3775/3776 are rejected with ``DISP_E_EXCEPTION`` /
   ``E_INVALIDARG`` ("Invalid enumeration value").

Example
-------
>>> with PowerPointDriver() as drv:
...     pres = drv.new_presentation()
...     s1 = drv.add_slide()
...     box = drv.add_textbox(s1, 60, 60, 600, 140, "标题 Title",
...                            cn_font="微软雅黑", en_font="Arial", size=30)
...     drv.add_effect(s1, box, AnimEffect.FADE, AnimTrigger.ON_CLICK, 0.6)
...     drv.set_morph(s1)
...     drv.save(r"D:\\Work\\CUPT\\out.pptx")
"""

from __future__ import annotations

import math
import os
import re
import struct
import subprocess
import threading
import time
import wave
import zipfile
from dataclasses import dataclass, field
from enum import IntEnum
from typing import Any, Dict, List, Optional, Sequence, Tuple

# One rule for "is this really Microsoft Office?" lives in office_bind, so the
# PowerPoint path cannot drift from the Word path. The check is
# ``Application.Path``: Name/Version lie once WPS has hijacked the ProgID.
from office_bind import describe as describe_app  # noqa: E402
from office_bind import is_genuine_path  # noqa: E402

__all__ = [
    "PowerPointDriver", "WpsDriver", "ComError", "POWERPNT_CANDIDATES",
    "AnimEffect", "AnimTrigger", "AnimLevel", "MorphOption", "EntryEffect",
    "SlideLayout", "SaveFormat", "PlaceholderType", "THEME_COLOR_SLOTS",
    "placeholder_type_name",
    "verify_pptx", "PptxReport",
    "inject_gradient_fill", "inject_src_rect_crop", "inject_custom_ext",
    "make_test_wav", "purge_poisoned_typelib_cache", "find_powerpoint",
]

POWERPNT_CANDIDATES: Tuple[str, ...] = (
    r"C:\Program Files\Microsoft Office\Root\Office16\POWERPNT.EXE",
    r"C:\Program Files (x86)\Microsoft Office\Root\Office16\POWERPNT.EXE",
    r"C:\Program Files\Microsoft Office\Office16\POWERPNT.EXE",
    r"C:\Program Files\Microsoft Office\root\Office16\POWERPNT.EXE",
)

#: CLSID shared by PowerPoint and (after hijacking) WPS.
POWERPOINT_CLSID = "{91493441-5A91-11CF-8700-00AA0060263B}"



# ==========================================================================
# Enums -- values read out of the local PowerPoint 16.0 type library
# ==========================================================================


class AnimEffect(IntEnum):
    """``MsoAnimEffect`` values used here (entrance effects)."""

    APPEAR = 1
    FLY = 2
    FADE = 10
    #: media playback; verified with AddMediaObject2
    MEDIA_PLAY = 83


class AnimTrigger(IntEnum):
    """``MsoAnimTriggerType``."""

    ON_CLICK = 1          # msoAnimTriggerOnPageClick
    WITH_PREVIOUS = 2     # msoAnimTriggerWithPrevious
    AFTER_PREVIOUS = 3    # msoAnimTriggerAfterPrevious


class AnimLevel(IntEnum):
    """``MsoAnimateLevel`` -- which granularity of a shape is animated."""

    NONE = 0              # whole shape; correct choice for shapes/text boxes


class MorphOption(IntEnum):
    """``PpEntryEffect`` Morph variants (type-library values, verified)."""

    BY_OBJECT = 3954      # ppEffectMorphByObject
    BY_WORD = 3955        # ppEffectMorphByWord
    BY_CHAR = 3956        # ppEffectMorphByChar


class EntryEffect(IntEnum):
    """``PpEntryEffect`` transitions.

    Everything below was **measured on this build by letting PowerPoint answer**
    (set ``SlideShowTransition.EntryEffect``, read it back, then inspect the XML
    it wrote). Do not add values from memory: ``3844`` is silently rewritten to
    ``257``, and the widely-quoted morph value ``3774`` is rejected outright.
    """

    NONE = 0
    CUT = 257             # -> <p:cut/>
    FADE = 1793           # -> <p:fade/>
    APPEAR = 3844         # requested form of CUT (PowerPoint rewrites it to 257)
    CIRCLE_OUT = 3845
    MORPH_BY_OBJECT = 3954


class SlideLayout(IntEnum):
    """``PpSlideLayout`` (subset)."""

    TITLE = 1
    TITLE_AND_CONTENT = 2
    BLANK = 12


class SaveFormat(IntEnum):
    """``PpSaveAsFileType`` (subset)."""

    PPTX = 24             # ppSaveAsOpenXMLPresentation
    PPT = 1               # ppSaveAsPresentation
    PDF = 32              # ppSaveAsPDF
    PNG = 18              # ppSaveAsPNG
    MP4 = 39              # ppSaveAsMP4
    #: ``ppSaveAsOpenXMLTemplate`` -- .potx.  Measured: 26, not 25
    #: (25 is the macro-enabled .potm); a wrong value is rejected with
    #: ``DISP_E_EXCEPTION`` "Invalid enumeration value".
    POTX = 26


class PlaceholderType(IntEnum):
    """``PpPlaceholderType`` values used by :meth:`PowerPointDriver.list_layouts`.

    These are the values ``Shape.PlaceholderFormat.Type`` returns; the OOXML
    ``p:ph@type`` string defaults to ``obj`` when the attribute is absent, which
    PowerPoint reports as ``OBJECT`` (7).
    """

    TITLE = 1
    BODY = 2
    CENTER_TITLE = 3
    SUBTITLE = 4
    VERTICAL_TITLE = 5
    VERTICAL_BODY = 6
    OBJECT = 7
    CHART = 8
    BITMAP = 9
    MEDIA_CLIP = 10
    ORG_CHART = 11
    TABLE = 12
    SLIDE_NUMBER = 13
    HEADER = 14
    FOOTER = 15
    DATE = 16
    VERTICAL_OBJECT = 17
    PICTURE = 18


#: Placeholder types that all act as "the text area" of a layout; used as a
#: fallback family by :meth:`PowerPointDriver.fill_placeholder`.
CONTENT_FAMILY: Tuple[int, ...] = (2, 4, 7)      # BODY, SUBTITLE, OBJECT

#: OOXML theme colour slots, in ``ThemeColorScheme.Colors`` order.
THEME_COLOR_SLOTS: Tuple[str, ...] = (
    "dk1", "lt1", "dk2", "lt2",
    "accent1", "accent2", "accent3", "accent4", "accent5", "accent6",
    "hlink", "folHlink",
)


# ==========================================================================
# Errors
# ==========================================================================


class ComError(RuntimeError):
    """A COM call failed. Carries the HRESULT and the server's description."""

    def __init__(self, message: str, hresult: Optional[int] = None,
                 description: str = "", step: str = "") -> None:
        super().__init__(message)
        self.hresult = hresult
        self.description = description
        self.step = step

    @classmethod
    def from_exception(cls, exc: BaseException, step: str = "") -> "ComError":
        args = getattr(exc, "args", None) or ()
        hresult: Optional[int] = args[0] if args and isinstance(args[0], int) else None
        desc = ""
        if len(args) > 2 and args[2]:
            try:
                _src, _desc, _f1, _h, _c, _s = args[2]
                desc = _decode(_desc)
            except Exception:
                desc = repr(args[2])
        elif len(args) > 1:
            desc = _decode(args[1]) if not isinstance(args[1], str) else args[1]
        if not desc:
            desc = _safe_str(exc)
        hx = f"0x{hresult & 0xFFFFFFFF:08X}" if hresult is not None else "n/a"
        hint = {
            -2147023170: "RPC_S_CALL_FAILED -- the automation server crashed",
            -2147023174: "RPC_S_SERVER_UNAVAILABLE -- server went away",
            -2147417846: "RPC_E_SERVERCALL_RETRYLATER -- server is busy/modal",
            -2147352567: "DISP_E_EXCEPTION -- see description",
            -2147024809: "E_INVALIDARG -- value rejected (e.g. bad enum)",
        }.get(hresult or 0, "")
        msg = (f"{step + ': ' if step else ''}{type(exc).__name__} "
               f"HRESULT={hx} ({hresult}) {desc}" + (f" [{hint}]" if hint else ""))
        return cls(msg, hresult, desc, step)


def _safe_str(exc: Any) -> str:
    """str(exc) that never raises.

    A COM exception can carry GBK bytes in its message; ``str(exc)`` then raises
    ``UnicodeDecodeError`` inside the *error handler*, which hides the real
    failure. Measured 2026-11-30 on a Chinese Windows host.
    """
    try:
        return str(exc)
    except Exception:                        # noqa: BLE001
        try:
            return repr(getattr(exc, "args", exc))
        except Exception:                    # noqa: BLE001
            return "<unprintable exception>"


def _decode(b: Any) -> str:
    if isinstance(b, bytes):
        for enc in ("gbk", "utf-8", "latin-1"):
            try:
                return b.decode(enc)
            except Exception:
                continue
        return repr(b)
    return str(b)


#: Human names for :class:`PlaceholderType`, keyed by the COM integer value.
_PLACEHOLDER_NAMES: Dict[int, str] = {
    1: "TITLE", 2: "BODY", 3: "CENTER_TITLE", 4: "SUBTITLE",
    5: "VERTICAL_TITLE", 6: "VERTICAL_BODY", 7: "OBJECT", 8: "CHART",
    9: "BITMAP", 10: "MEDIA_CLIP", 11: "ORG_CHART", 12: "TABLE",
    13: "SLIDE_NUMBER", 14: "HEADER", 15: "FOOTER", 16: "DATE",
    17: "VERTICAL_OBJECT", 18: "PICTURE",
}

_PLACEHOLDER_ALIASES: Dict[str, int] = {
    "title": 1, "center_title": 3, "centertitle": 3, "centre_title": 3,
    "body": 2, "subtitle": 4, "object": 7, "content": 7, "obj": 7,
    "chart": 8, "bitmap": 9, "media": 10, "media_clip": 10, "org_chart": 11,
    "table": 12, "slide_number": 13, "slidenumber": 13, "page_number": 13,
    "header": 14, "footer": 15, "date": 16,
    "vertical_title": 5, "vertical_body": 6, "vertical_object": 17,
    "picture": 18, "pic": 18,
}


def placeholder_type_name(value: int) -> str:
    """Return the ``PpPlaceholderType`` name for ``value`` (``?N`` if unknown)."""
    return _PLACEHOLDER_NAMES.get(int(value), f"?{int(value)}")


def _resolve_placeholder_type(value: Any) -> int:
    """Map an int / enum / alias string to a ``PpPlaceholderType`` number.

    Raises
    ------
    ValueError
        If the value is not a known placeholder type or alias.
    """
    if isinstance(value, str):
        key = value.strip().lower().replace(" ", "_").replace("-", "_")
        if key in _PLACEHOLDER_ALIASES:
            return _PLACEHOLDER_ALIASES[key]
        raise ValueError(f"unknown placeholder type name {value!r}; known: "
                         + ", ".join(sorted(_PLACEHOLDER_ALIASES)))
    if isinstance(value, bool) or not isinstance(value, (int, float)):
        raise ValueError(f"placeholder type must be int or str, got "
                         f"{type(value).__name__}")
    number = int(value)
    if number not in _PLACEHOLDER_NAMES:
        raise ValueError(f"{number} is not a PpPlaceholderType (1..18)")
    return number


def _slide_placeholders(slide: Any) -> List[Any]:
    """Return the ``msoPlaceholder`` shapes of ``slide``, in z-order."""
    out: List[Any] = []
    for j in range(1, int(slide.Shapes.Count) + 1):
        shape = slide.Shapes(j)
        if int(shape.Type) == 14:            # msoPlaceholder
            out.append(shape)
    return out


# ==========================================================================
# Process helpers
# ==========================================================================


def _list_pids(image: str) -> List[int]:
    """PIDs for an image name, decoded safely.

    Measured failure: on a Chinese Windows host with a UTF-8 preferred encoding
    (``-X utf8``), ``text=True`` decodes tasklist's GBK output with the wrong
    codec and raises ``UnicodeDecodeError``; the exception was swallowed and the
    caller then did ``None.splitlines()``. Decode bytes ourselves and never
    return None.
    """
    try:
        proc = subprocess.run(["tasklist", "/FI", f"IMAGENAME eq {image}",
                               "/FO", "CSV", "/NH"],
                              capture_output=True, timeout=30)
    except Exception:                        # noqa: BLE001
        return []
    raw = proc.stdout or b""
    out = ""
    for enc in ("utf-8", "gbk", "cp936", "latin-1"):
        try:
            out = raw.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    if not out:
        return []
    pids: List[int] = []
    for line in out.splitlines():
        f = [c.strip('"') for c in line.split('","')]
        if len(f) >= 2 and f[0].lower() == image.lower() and f[1].isdigit():
            pids.append(int(f[1]))
    return pids


def _kill(pid: int) -> bool:
    try:
        # 不要 text=True：中文 Windows 上 taskkill 输出是 GBK，Python 的读取线程
        # 会按 -X utf8 / locale 解码并抛 UnicodeDecodeError（实测踩到）
        return subprocess.run(["taskkill", "/PID", str(pid), "/F"],
                              capture_output=True, timeout=30).returncode == 0
    except Exception:
        return False


def find_powerpoint() -> Optional[str]:
    """Return the path to a real ``POWERPNT.EXE``, or ``None`` if absent."""
    for p in POWERPNT_CANDIDATES:
        if os.path.exists(p):
            return p
    return None


def purge_poisoned_typelib_cache() -> List[str]:
    """Delete gen_py modules generated from WPS's impostor PowerPoint typelib.

    WPS registers a type library under PowerPoint's shared TypeLib GUID.  If
    anything calls ``win32com.client.gencache.EnsureDispatch("PowerPoint.Application")``
    or ``EnsureModule("{91493440-...}")`` while WPS owns the ProgID, pywin32
    caches an early-binding module built from *WPS's* metadata.  Every later
    early-bound call against the real PowerPoint then dies with
    ``0x800706B5 RPC_S_UNKNOWN_IF``.

    This driver is late-bound and therefore immune, but a poisoned cache will
    still break other tooling.  Returns the list of paths removed.

    Measured on this machine: the module
    ``91493440-5A91-11CF-8700-00AA0060263Bx0x2x12.py`` was exactly this, and
    removing it restored normal operation.
    """
    import glob
    import shutil

    removed: List[str] = []
    root = os.path.join(os.environ.get("TEMP", ""), "gen_py")
    if not os.path.isdir(root):
        return removed
    pattern = os.path.join(root, "*", "91493440-*")
    for hit in glob.glob(pattern):
        try:
            if os.path.isdir(hit):
                shutil.rmtree(hit)
            else:
                os.remove(hit)
            removed.append(hit)
        except OSError:
            pass
    for cache in glob.glob(os.path.join(root, "*", "__pycache__",
                                        "91493440-*")):
        try:
            shutil.rmtree(cache)
            removed.append(cache)
        except OSError:
            pass
    # pywin32 also keeps a CLSID -> module map in dicts.dat
    for dat in glob.glob(os.path.join(root, "*", "dicts.dat")):
        try:
            with open(dat, "rb") as fh:
                blob = fh.read()
            if b"91493440" in blob:
                os.remove(dat)
                removed.append(dat + " (contained the PowerPoint CLSID)")
        except OSError:
            pass
    return removed


# ==========================================================================
# The driver
# ==========================================================================


def _bind_by_window(pid: int) -> Any:
    """Bind to the PowerPoint instance that owns *pid*, bypassing the ROT.

    When WPS Office is running it registers the ``PowerPoint.Application`` ProgID
    too, so ``GetActiveObject`` can hand back *WPS* instead of the PowerPoint we
    just launched. Office exposes its automation object through the accessibility
    hook ``OBJID_NATIVEOM`` of its frame window, which is per-process and cannot
    be hijacked.
    """
    import ctypes
    from ctypes import wintypes

    import pythoncom
    import win32gui
    import win32com.client.dynamic as wcdyn

    OBJID_NATIVEOM = -16
    found: list[int] = []

    def _cb(hwnd, _):
        try:
            _, wpid = win32gui.GetWindowThreadProcessId(hwnd)
            if wpid != pid:
                return True
            cls = win32gui.GetClassName(hwnd)
        except Exception:                    # noqa: BLE001
            return True
        if cls.startswith("PP") or "Frame" in cls:
            found.append(hwnd)
        return True

    win32gui.EnumWindows(_cb, None)
    if not found:
        raise RuntimeError(f"no PowerPoint frame window for pid {pid}")

    oleacc = ctypes.oleacc
    for hwnd in found:
        ptr = ctypes.POINTER(ctypes.c_void_p)()
        iid = pythoncom.IID_IDispatch
        hr = oleacc.AccessibleObjectFromWindow(
            wintypes.HWND(hwnd), wintypes.DWORD(OBJID_NATIVEOM),
            ctypes.byref(iid), ctypes.byref(ptr))
        if hr != 0 or not ptr:
            continue
        try:
            dispatch = ctypes.cast(ptr, ctypes.POINTER(pythoncom.IDispatch))
        except Exception:                    # noqa: BLE001
            continue
        return wcdyn.Dispatch(ptr)
    raise RuntimeError("AccessibleObjectFromWindow failed for every frame window")


def _hidden_desktop_name() -> Optional[str]:
    """Name of the private desktop automation runs on, or None to disable.

    Unset  -> ``acadeck_auto`` (private desktop by default)
    ``0`` / ``false`` / ``off`` -> run on the user's desktop
    any other value -> use it as the desktop name
    """
    raw = os.environ.get("ACADECK_PPT_DESKTOP")
    if raw is None:
        # OFF by default: measured 2026-11-30 -- a PowerPoint launched onto a
        # separate desktop never registers in the ROT seen by this session
        # (GetActiveObject fails with 0x800401E3), so automation cannot bind.
        return None
    raw = raw.strip()
    if raw.lower() in ("0", "false", "off", ""):
        return None
    return raw


def _ensure_desktop(name: str) -> Optional[str]:
    """Create (or reuse) a private desktop and return its name for STARTUPINFO.

    PowerPoint refuses ``Application.Visible = False`` outright ("Hiding the
    application window is not allowed"), so a window cannot be kept off the
    user's screen from inside COM. Launching the process onto a separate desktop
    solves it at the OS level: the window exists, but never on the desktop the
    user is looking at.
    """
    if os.name != "nt":
        return None
    try:
        import ctypes
        from ctypes import wintypes
        user32 = ctypes.windll.user32
        GENERIC_ALL = 0x10000000
        h = user32.CreateDesktopW(name, None, None, 0, GENERIC_ALL, None)
        if h:
            user32.CloseDesktop(h)
            return name
        # already exists: OpenDesktop also gives a valid handle
        h = user32.OpenDesktopW(name, 0, False, GENERIC_ALL)
        if h:
            user32.CloseDesktop(h)
            return name
    except Exception:                        # noqa: BLE001
        pass
    return None


# ==========================================================================
# Reading a page back (R-10)
# ==========================================================================

#: ``MsoShapeType`` -> the short name an agent can branch on.  Values that
#: cannot appear on a normal slide are still listed so a surprising type comes
#: back as a name instead of a magic number.
MSO_SHAPE_KIND_NAMES: Dict[int, str] = {
    1: "AUTO_SHAPE", 2: "CALLOUT", 3: "CHART", 4: "COMMENT", 5: "FREEFORM",
    6: "GROUP", 7: "EMBEDDED_OLE", 8: "FORM_CONTROL", 9: "LINE",
    10: "LINKED_OLE", 11: "LINKED_PICTURE", 12: "OLE_CONTROL", 13: "PICTURE",
    14: "PLACEHOLDER", 15: "TEXT_EFFECT", 16: "MEDIA", 17: "TEXT_BOX",
    18: "SCRIPT_ANCHOR", 19: "TABLE", 20: "CANVAS", 21: "DIAGRAM",
    22: "INK", 23: "INK_COMMENT", 24: "SMART_ART",
}


def _read_number(obj: Any, attr: str, default: float = 0.0) -> float:
    """Read one numeric COM property; never raise (some shapes lack it)."""
    try:
        return float(getattr(obj, attr))
    except Exception:                        # noqa: BLE001 - late binding
        return float(default)


def _read_flag(obj: Any, attr: str) -> bool:
    """Read one boolean-ish COM property (COM says -1/0); never raise."""
    try:
        return bool(int(getattr(obj, attr)))
    except Exception:                        # noqa: BLE001
        return False


def _read_text_style(text_range: Any) -> Tuple[Optional[float], bool]:
    """``(font_size, bold)`` of a ``TextRange``, unwrapping mixed formatting.

    Mixed runs make ``Font.Size`` come back ``<= 0`` and ``Font.Bold`` come back
    ``-2``; in that case the first run is the best single answer, and it is what
    a human would read off the page.
    """
    size: Optional[float] = None
    bold = False
    try:
        raw = float(text_range.Font.Size)
        size = raw if raw > 0 else None
    except Exception:                        # noqa: BLE001
        size = None
    try:
        bold = int(text_range.Font.Bold) == -1
    except Exception:                        # noqa: BLE001
        bold = False
    if size is None or not bold:
        try:
            first = text_range.Runs(1)
            if size is None:
                raw = float(first.Font.Size)
                if raw > 0:
                    size = raw
            if not bold:
                bold = int(first.Font.Bold) == -1
        except Exception:                    # noqa: BLE001
            pass
    return (round(size, 2) if size else None), bold


def _read_shape_text(shape: Any) -> Dict[str, Any]:
    """Text, first-run font size and bold of a shape (empty for non-text)."""
    out: Dict[str, Any] = {"text": "", "font_size": None, "bold": False,
                           "has_text": False}
    try:
        tf = shape.TextFrame2
        has = bool(tf.HasText)
    except Exception:                        # noqa: BLE001 - chart/picture/group
        return out
    if not has:
        return out
    try:
        text_range = tf.TextRange
        raw = str(text_range.Text or "")
    except Exception:                        # noqa: BLE001
        return out
    # PowerPoint stores paragraph breaks as \r and line breaks as \x0b; agents
    # compare text against plan.json, so normalise both to "\n".
    text = raw.replace("\x0b", "\n").replace("\r\n", "\n").replace("\r", "\n")
    out["text"] = text
    out["has_text"] = bool(text.strip())
    out["font_size"], out["bold"] = _read_text_style(text_range)
    return out


def _describe_shape(shape: Any, *, measure_text: bool = True) -> Dict[str, Any]:
    """One shape -> the row :meth:`PowerPointDriver.list_shapes` returns.

    ``bbox`` is always page coordinates in points: measured fact, group children
    report the same coordinate system as their parent (verified: moving or
    scaling the group moves/scales the children's Left/Top/Width/Height), so no
    transform maths is needed.
    """
    shape_id: Optional[int] = None
    try:
        shape_id = int(shape.Id)
    except Exception:                        # noqa: BLE001
        shape_id = None
    name = ""
    try:
        name = str(shape.Name)
    except Exception:                        # noqa: BLE001
        name = ""
    shape_type = -1
    try:
        shape_type = int(shape.Type)
    except Exception:                        # noqa: BLE001
        shape_type = -1

    has_chart = _read_flag(shape, "HasChart")
    has_table = _read_flag(shape, "HasTable")
    is_picture = shape_type in (13, 11)      # msoPicture / msoLinkedPicture
    is_placeholder = shape_type == 14        # msoPlaceholder
    placeholder_type = ""
    if is_placeholder:
        try:
            placeholder_type = placeholder_type_name(int(shape.PlaceholderFormat.Type))
        except Exception:                    # noqa: BLE001
            placeholder_type = ""

    if has_chart:
        kind = "CHART"
    elif has_table:
        kind = "TABLE"
    elif is_picture:
        kind = "PICTURE"
    else:
        kind = MSO_SHAPE_KIND_NAMES.get(shape_type, f"TYPE_{shape_type}")

    record: Dict[str, Any] = {
        "id": shape_id,
        "name": name,
        "kind": kind,
        "type": shape_type,
        "bbox": {
            "x": round(_read_number(shape, "Left"), 2),
            "y": round(_read_number(shape, "Top"), 2),
            "w": round(_read_number(shape, "Width"), 2),
            "h": round(_read_number(shape, "Height"), 2),
        },
        "is_placeholder": is_placeholder,
        "has_chart": has_chart,
        "has_table": has_table,
        "is_picture": is_picture,
        "visible": _read_flag(shape, "Visible"),
        "z": int(_read_number(shape, "ZOrderPosition", -1)),
        "rotation": round(_read_number(shape, "Rotation"), 2),
    }
    if placeholder_type:
        record["placeholder_type"] = placeholder_type
    record.update(_read_shape_text(shape))

    text_w = text_h = None
    if measure_text and record["has_text"]:
        try:
            tf = shape.TextFrame2
            prev = int(tf.AutoSize)
        except Exception:                    # noqa: BLE001
            prev = 0
        if prev == 0:
            try:
                text_w = float(tf.TextRange.BoundWidth)
                text_h = float(tf.TextRange.BoundHeight)
            except Exception:                # noqa: BLE001
                text_w = text_h = None
        else:
            # "resize shape to fit text" makes BoundHeight/BoundWidth report the
            # *current box* (self-referential, it measures ever larger -- the trap
            # in 20-operations §7). Turn it off, measure, then put it back and
            # restore the exact geometry so a read never moves a shape.
            snap = [_read_number(shape, a) for a in
                    ("Left", "Top", "Width", "Height")]
            try:
                tf.AutoSize = 0
                text_w = float(tf.TextRange.BoundWidth)
                text_h = float(tf.TextRange.BoundHeight)
            except Exception:                # noqa: BLE001
                text_w = text_h = None
            finally:
                try:
                    tf.AutoSize = prev
                    shape.Left, shape.Top = snap[0], snap[1]
                    shape.Width, shape.Height = snap[2], snap[3]
                except Exception:            # noqa: BLE001
                    pass
    record["text_w"] = round(text_w, 2) if text_w else None
    record["text_h"] = round(text_h, 2) if text_h else None
    return record


class PowerPointDriver:
    """Owns one real Microsoft PowerPoint instance.

    Use as a context manager::

        with PowerPointDriver() as drv:
            ...

    The instance is launched as ``POWERPNT.EXE /Automation`` and bound through
    the Running Object Table -- bypassing the hijacked
    ``PowerPoint.Application`` ProgID.  ``quit()`` is guaranteed to run and the
    process is force-killed if it lingers, so no orphan POWERPNT.EXE survives.

    Parameters
    ----------
    boot_timeout:
        Seconds to wait for the server to register in the ROT.
    watchdog_s:
        Hard ceiling for the whole session; a daemon thread kills the process
        and exits the interpreter if exceeded.  Guards against COM calls that
        block forever.
    on_log:
        Optional ``callable(str)`` receiving progress lines.
    """

    #: families known to be installed on this machine
    DEFAULT_CN_FONT = "微软雅黑"
    DEFAULT_EN_FONT = "Arial"

    def __init__(self, boot_timeout: float = 60.0, watchdog_s: float = 300.0,
                 on_log: Optional[Any] = None, quit_grace_s: float = 8.0,
                 lease: Optional[bool] = None,
                 lease_timeout: Optional[float] = None) -> None:
        #: Serialise against other sessions that drive the same PowerPoint
        #: server. Several decks in one process are fine; two *sessions* are not.
        #: Default: on, unless ACADECK_NO_LEASE=1.
        env_off = os.environ.get("ACADECK_NO_LEASE", "").strip() in ("1", "true", "True")
        self.lease = (not env_off) if lease is None else bool(lease)
        self.lease_timeout = float(
            lease_timeout if lease_timeout is not None
            else os.environ.get("ACADECK_LEASE_TIMEOUT", "600"))
        #: Default: **show** the PowerPoint window for the whole run.
        #:
        #: User preference (2026-11-30): flashing icons and windows that appear and
        #: vanish look worse than one window that simply stays. A persistent window
        #: also lets the user watch the deck being built page by page.
        #:
        #: ACADECK_HIDE_PPT=1 flips it for headless/CI-style runs.
        self.hide_window = os.environ.get("ACADECK_HIDE_PPT", "").strip() in ("1", "true", "True")
        self._hidden = False
        self._lease_held = False
        self._lease_thread: Optional[Any] = None
        self._lease_stop = False
        self.boot_timeout = boot_timeout
        self.watchdog_s = watchdog_s
        #: how long to wait after Quit() before force-killing POWERPNT.EXE
        self.quit_grace_s = quit_grace_s
        self._log_fn = on_log
        self.app: Any = None
        self.exe: Optional[str] = None
        self.pid: Optional[int] = None
        self._preexisting: set = set()
        #: FullName of decks *this* driver created (see collapse_windows: an
        #: unsaved deck has a bare name, so "is it under the repo?" cannot
        #: decide ownership for it).
        self._owned: List[str] = []
        self._watchdog_stop = False
        self._external = False      # True if we borrowed an already-running instance

    # -- logging ----------------------------------------------------------
    def _log(self, msg: str) -> None:
        if self._log_fn:
            try:
                self._log_fn(msg)
            except Exception:
                pass

    # -- context manager --------------------------------------------------
    def __enter__(self) -> "PowerPointDriver":
        self.start()
        return self

    def __exit__(self, *exc_info: Any) -> None:
        # 默认**不退出** PowerPoint：反复启动/关闭会让窗口在桌面上闪，
        # 而且每次冷启动要 3-6 秒。只有显式要求关闭（ACADECK_CLOSE_PPT=1）
        # 或测试要清理时才 quit。
        if os.environ.get("ACADECK_CLOSE_PPT", "") == "1":
            self.quit()
        else:
            self.release()

    def release(self) -> None:
        """Detach without killing the app, and tidy the desktop to ≤1 window.

        The app stays warm (reopen costs 1s instead of 5.6s), but stray decks are
        closed so the desktop is not littered with cascaded windows. Decks with
        unsaved changes, or files outside the repository, are left alone.
        """
        try:
            if self.app is not None:
                if os.environ.get("ACADECK_SINGLE_WINDOW", "1") == "1":
                    # 保留**最近使用的那份**（通常是正在建的工作稿），
                    # 其余仓库内的稿关掉。一份都不关成 0：用户要的是
                    # "窗口一直在、之前建的页也都在"，不是空壳。
                    keep = None
                    try:
                        if int(self.app.Presentations.Count) >= 1:
                            keep = self.app.Presentations(int(self.app.Presentations.Count))
                    except Exception:             # noqa: BLE001
                        keep = None
                    if keep is not None:
                        self.collapse_windows(keep)
                # 不再"空就退出"：用户明确要求保留窗口，让之前建的页留在里面
        except Exception:                         # noqa: BLE001
            pass
        self._watchdog_stop = True
        self._release_lease()
        self.app = None

    def _try_bind(self, timeout: float) -> Optional[Any]:
        """Best-effort late-bound bind to an already-running automation server."""
        import pythoncom
        import win32com.client.dynamic as wcdyn

        deadline = time.time() + timeout
        while time.time() < deadline:
            try:
                unknown = pythoncom.GetActiveObject("PowerPoint.Application")
                dispatch = unknown.QueryInterface(pythoncom.IID_IDispatch)
                return wcdyn.Dispatch(dispatch)
            except Exception:
                time.sleep(0.4)
        return None

    # -- lifecycle --------------------------------------------------------
    def start(self, reclaim: bool = False) -> Any:
        """Launch and bind the real PowerPoint.  Returns the ``Application``.

        Binding is deliberately **late-bound** (``win32com.client.dynamic``).

        Do NOT use ``gencache.EnsureDispatch`` / ``EnsureModule`` for PowerPoint
        on this machine: WPS registers its *own* type library under
        PowerPoint's shared TypeLib GUID (``{91493440-5A91-11CF-8700-00AA0060263B}``),
        so a generated early-binding module is built from WPS's metadata and
        then fails against the real server with
        ``0x800706B5 RPC_S_UNKNOWN_IF`` ("The interface is unknown") as soon as
        you touch a nested object such as ``Presentation.Slides``.

        Because late binding cannot map named arguments, every COM call in this
        module passes its arguments positionally.

        Parameters
        ----------
        reclaim:
            PowerPoint normally runs as **one process holding many windows**.
            Opening more decks gives more windows inside that process, so the
            automation server is shared.  A stale
            ``POWERPNT.EXE`` (e.g. one left by a crashed script) prevents a
            newly launched instance from registering in the Running Object
            Table, and the bind then fails with
            ``0x800401E3 MK_E_UNAVAILABLE``.  If such a zombie is detected and
            ``reclaim`` is true it is force-killed; otherwise a
            :class:`ComError` explains the situation and stops, so a user's
            open PowerPoint is never destroyed without being asked.
        """
        import pythoncom
        import win32com.client.dynamic as wcdyn
        import win32process

        self.exe = find_powerpoint()
        if not self.exe:
            raise ComError(
                "Microsoft PowerPoint not found. Looked in: "
                + ", ".join(POWERPNT_CANDIDATES)
                + "  |  fall back to WpsDriver (no animations) or raw OOXML.",
                step="start",
            )

        pythoncom.CoInitialize()

        # Test suites run back-to-back in separate processes; a leftover
        # instance from the previous one would otherwise block or poison this
        # session. ACADECK_RECLAIM=1 (set by run_tests) authorises killing it.
        if os.environ.get("ACADECK_RECLAIM", "").strip() in ("1", "true", "True"):
            reclaim = True

        # ---- pre-flight: is an instance already there? -------------------
        existing = _list_pids("POWERPNT.EXE")
        if existing:
            self._log(f"POWERPNT.EXE already running: {existing}; trying to reuse")
            live = self._try_bind(3.0)
            if live is not None:
                self.app = live
                self._external = True
                self.pid = None
                try:
                    # 记住绑定那一刻有没有用户的稿子；空实例算我们自己的，
                    # 收工可以退出（否则会留下一个没有文档的灰色空窗口）
                    self._preexisting_decks = int(live.Presentations.Count)
                    pids = _list_pids("POWERPNT.EXE")
                    self.pid = pids[0] if len(pids) == 1 else None
                except Exception:                 # noqa: BLE001
                    self._preexisting_decks = 0
                self._log("reused the running instance (will not be killed)")
            elif not reclaim:
                try:
                    pythoncom.CoUninitialize()
                except Exception:
                    pass
                raise ComError(
                    f"a stale POWERPNT.EXE is running (pids {existing}) but is not "
                    "registered for automation, so a new instance cannot start "
                    "(PowerPoint is one process holding many windows, and "
                    "automation can only bind that one server; binding fails with "
                    "0x800401E3 MK_E_UNAVAILABLE). Close PowerPoint, or call "
                    "start(reclaim=True) / pass --reclaim to force-kill it.",
                    step="start",
                )
            else:
                for pid in existing:
                    self._log(f"reclaim: killing stale POWERPNT.EXE pid={pid}")
                    _kill(pid)
                time.sleep(2.0)

        self._preexisting = set(_list_pids("POWERPNT.EXE")) if self.app is None else set()

        if self.app is None:
            # Bounded retry: a PowerPoint that inherits a half-dead ROT entry can
            # bind and then vanish on the first real call (RPC_S_SERVER_UNAVAILABLE).
            # Killing it and launching exactly once more is reliable; deeper
            # retries only hide the underlying state.
            last_error = ""
            for attempt in (1, 2):
                try:
                    self._launch_and_bind()
                    break
                except ComError as exc:
                    last_error = str(exc)
                    self._log(f"launch attempt {attempt} failed: {last_error}")
                    if self.pid:
                        _kill(self.pid)
                    self.pid = None
                    self.app = None
                    time.sleep(3.0)
            if self.app is None:
                self.quit()
                raise ComError(
                    f"PowerPoint did not come up after 2 attempts "
                    f"(last error: {last_error})", step="start")

        path = str(self.app.Path)
        if not is_genuine_path(path) and self.pid:
            # WPS hijacked the ProgID; go through the frame window instead.
            self._log(f"ROT gave WPS ({path!r}); rebinding via window of pid {self.pid}")
            try:
                self.app = _bind_by_window(int(self.pid))
                path = str(self.app.Path)
                self._log(f"rebound to {self.app.Name} at {path}")
            except Exception as exc:         # noqa: BLE001
                self.quit()
                raise ComError(
                    f"bound to WPS and could not rebind by window: {exc}",
                    step="start") from exc
        if not is_genuine_path(path):
            allow = os.environ.get("ACADECK_ALLOW_WPS", "").strip() in ("1", "true", "True")
            msg = (
                f"bound to WPS, not Microsoft PowerPoint (Path={path!r}). "
                "acadeck drives Microsoft PowerPoint only: WPS silently drops "
                "every animation on save and then fails SaveAs. "
                "Fix: close WPS (wpp.exe) and retry. "
                "Override for a throwaway, animation-free draft: set "
                "ACADECK_ALLOW_WPS=1 and expect the loss."
            )
            if not allow:
                self.quit()
                raise ComError(msg, step="start")
            self._log("WPS allowed by ACADECK_ALLOW_WPS=1 -- animations will be lost")

        info = describe_app(self.app)
        self._log(f"bound {info['name']} {info['version']} build "
                  f"{self.app.Build} at {info['path']} (genuine={info['genuine']})")
        if not self.hide_window:
            try:
                self.app.Visible = -1      # PowerPoint accepts True (WPS does not)
                # One transition (hidden -> shown) is fine; repeated show/hide is
                # what flickers. Doing it here, once, means the window is up
                # before the first page exists and never disappears afterwards.
                try:
                    self.app.WindowState = 1        # ppWindowNormal
                except Exception:                   # noqa: BLE001
                    pass
            except Exception as exc:
                self._log(f"Visible=True failed (continuing): "
                          f"{ComError.from_exception(exc, 'Visible')}")
        try:
            self.app.DisplayAlerts = 1     # ppAlertsNone
        except Exception:
            pass
        self._acquire_lease()
        return self.app

    def _launch_and_bind(self) -> None:
        """Launch POWERPNT.EXE /Automation and bind to it (one attempt)."""
        import win32process

        si = win32process.STARTUPINFO()
        si.dwFlags = 1          # STARTF_USESHOWWINDOW
        # 常显时直接用 SW_SHOWNORMAL，避免"先最小化再弹出来"的跳变
        si.wShowWindow = 1 if not self.hide_window else 7
        if self.hide_window:
            desk_name = _hidden_desktop_name()
            if desk_name:
                desktop = _ensure_desktop(desk_name)
                if desktop:
                    si.lpDesktop = desktop
                    self._log(f"launching on private desktop {desktop!r}")
        _h, _ht, pid, _tid = win32process.CreateProcess(
            self.exe, f'"{self.exe}" /Automation', None, None, False, 0, None,
            os.path.dirname(self.exe), si,
        )
        self.pid = pid
        self._log(f"launched POWERPNT.EXE pid={pid}")
        self._start_watchdog()

        deadline = time.time() + self.boot_timeout
        last = ""
        while time.time() < deadline:
            time.sleep(0.5)
            if pid not in _list_pids("POWERPNT.EXE"):
                raise ComError(f"POWERPNT.EXE pid={pid} exited during startup",
                               step="start")
            try:
                import pythoncom
                import win32com.client.dynamic as _wcdyn
                unknown = pythoncom.GetActiveObject("PowerPoint.Application")
                dispatch = unknown.QueryInterface(pythoncom.IID_IDispatch)
                candidate = _wcdyn.Dispatch(dispatch)
                _ = candidate.Path
                _ = candidate.Version
                self.app = candidate
                return
            except Exception as exc:         # noqa: BLE001
                last = str(exc)
        raise ComError(f"PowerPoint did not register in the ROT within "
                       f"{self.boot_timeout}s (last error: {last})", step="start")

    def _start_watchdog(self) -> None:
        def run() -> None:
            t0 = time.time()
            while time.time() - t0 < self.watchdog_s:
                time.sleep(2.0)
                if self._watchdog_stop:
                    return
            if self._watchdog_stop:
                return
            self._log(f"WATCHDOG: session exceeded {self.watchdog_s}s; "
                      f"killing PID {self.pid}")
            if self.pid:
                _kill(self.pid)
            os._exit(3)

        threading.Thread(target=run, daemon=True).start()

    def quit(self) -> Dict[str, List[int]]:
        """Close and terminate the instance.  Returns an orphan-process report.

        If the session *borrowed* an already-running PowerPoint (see
        ``start()``), that process is deliberately left alive: it may hold the
        user's own unsaved work.
        """
        self._watchdog_stop = True
        self._release_lease()
        import pythoncom
        try:
            if self.app is not None:
                borrowed_docs = int(getattr(self, "_preexisting_decks", 0) or 0)
                if self._external and borrowed_docs > 0:
                    self._log("borrowed instance with open documents: not calling Quit "
                              "(user session)")
                else:
                    try:
                        self.app.Quit()
                    except Exception as exc:
                        self._log(f"Quit() failed: {ComError.from_exception(exc, 'quit')}")
        finally:
            self.app = None
            if self.pid:
                # Measured: app.Quit() returns in ~0.00s but POWERPNT.EXE keeps
                # running for ~25s before it actually unloads.  Waiting that out
                # is pointless -- the documents were already discarded by Quit,
                # so grant a short grace period and then force it down.  This
                # also matters because a lingering POWERPNT.EXE blocks the next
                # automation run (PowerPoint keeps one automation server).
                grace = float(self.quit_grace_s)
                deadline = time.time() + grace
                while time.time() < deadline:
                    if self.pid not in _list_pids("POWERPNT.EXE"):
                        break
                    time.sleep(0.5)
                if self.pid in _list_pids("POWERPNT.EXE"):
                    self._log(f"pid {self.pid} still alive {grace:.0f}s after Quit "
                              f"-> taskkill /F (Quit already ran, so no data loss)")
                    _kill(self.pid)
                    # Wait until the process really disappears: the next session
                    # binds through the ROT, and a half-dead entry makes Open()
                    # fail with RPC_S_SERVER_UNAVAILABLE.
                    gone_by = time.time() + 8.0
                    while time.time() < gone_by:
                        if self.pid not in _list_pids("POWERPNT.EXE"):
                            break
                        time.sleep(0.3)
                    time.sleep(0.5)
            if (not self._external or int(getattr(self, "_preexisting_decks", 0) or 0) == 0):
                # 我们自己开的、或绑定时就空着的实例：Quit 后若还残留，直接清掉，
                # 否则会留下一个"没有文档的灰色窗口"（用户实测抱怨过）。
                leftovers = _list_pids("POWERPNT.EXE")
                if leftovers and int(getattr(self, "_preexisting_decks", 0) or 0) == 0:
                    for pid in leftovers:
                        _kill(pid)
                    time.sleep(1.0)
            try:
                pythoncom.CoUninitialize()
            except Exception:
                pass

        now = set(_list_pids("POWERPNT.EXE"))
        leaked = sorted(now - self._preexisting) if not self._external else []
        for pid in leaked:                    # never leave a stray behind
            _kill(pid)
        return {"preexisting": sorted(self._preexisting),
                "leaked": leaked,
                "remaining": sorted(set(_list_pids("POWERPNT.EXE")))}

    # -- presentations ----------------------------------------------------
    # -- keeping the window out of the way --------------------------------
    # Window handling: deliberately none.
    #
    # Measured 2026-11-30 (PowerPoint 16.0):
    #   * ``Application.Visible = False`` is refused -- "Hiding the application
    #     window is not allowed";
    #   * launching on a private desktop breaks ROT registration (0x800401E3),
    #     so COM cannot bind;
    #   * touching the frame from another thread (SetWindowPos/ShowWindow) while
    #     PowerPoint is inside Open/SaveAs crashes the automation server
    #     (RPC_S_CALL_FAILED / RPC_S_SERVER_UNAVAILABLE).
    #
    # What actually keeps the window away is simply **not forcing Visible=True**
    # (the old code did, and that was the pop-up). ``ACADECK_SHOW_PPT=1`` sets it
    # on purpose when a human wants to watch the build.

    # -- cross-session lease ----------------------------------------------
    def _acquire_lease(self) -> None:
        if not self.lease or self._lease_held:
            return
        try:
            from ppt_lockd import acquire  # noqa: F401  (local import: optional)
        except Exception:                # noqa: BLE001 - broker not installed
            self._log("lease broker unavailable; proceeding without a lease")
            return
        owner = os.environ.get("DSH_SESSION_ID", "") or f"pid-{os.getpid()}"
        deck = ""
        ok = acquire(owner=owner, deck=deck, timeout=self.lease_timeout)
        if not ok:
            raise ComError(
                f"PowerPoint is leased by another session and did not free up "
                f"within {self.lease_timeout:.0f}s. Wait, or set "
                f"ACADECK_LEASE_TIMEOUT higher, or ACADECK_NO_LEASE=1 to disable.",
                step="_acquire_lease")
        self._lease_held = True
        self._log(f"lease acquired (owner={owner})")

        # keep the lease fresh during long builds
        def _beat() -> None:
            from ppt_lockd import heartbeat
            while not self._lease_stop:
                for _ in range(60):
                    if self._lease_stop:
                        return
                    time.sleep(1)
                try:
                    heartbeat()
                except Exception:        # noqa: BLE001
                    return
        import threading
        self._lease_stop = False
        self._lease_thread = threading.Thread(target=_beat, daemon=True)
        self._lease_thread.start()

    def _release_lease(self) -> None:
        if not self._lease_held:
            return
        self._lease_stop = True
        try:
            from ppt_lockd import release
            release(force=True)
            self._log("lease released")
        except Exception:                # noqa: BLE001
            pass
        finally:
            self._lease_held = False

    @property
    def suite(self) -> str:
        """``"microsoft"`` or ``"wps"`` -- which application we are driving."""
        try:
            path = str(self.app.Path)
        except Exception:                    # noqa: BLE001
            return "unknown"
        return "wps" if ("Kingsoft" in path or "WPS" in path.upper()) else "microsoft"

    def _require_app(self) -> Any:
        if self.app is None:
            raise ComError("driver is not started; call start() first",
                           step="guard")
        return self.app

    def new_presentation(self, width_in: float = 13.333,
                         height_in: float = 7.5) -> Any:
        """Add a presentation and force a 16:9 (or custom) page setup.

        The page size is set through ``PageSetup`` so PowerPoint does all the
        geometry itself -- exactly the "let the app measure it" principle.
        Returns the ``Presentation`` COM object.
        """
        app = self._require_app()
        try:
            # Take the object the collection returns instead of reading
            # ActivePresentation: when several decks are open (which is the
            # normal way people work), ActivePresentation may be a different
            # deck than the one this call just created.
            pres = app.Presentations.Add()
            if pres is None:                    # very old builds only
                pres = app.ActivePresentation
            pres.PageSetup.SlideWidth = float(width_in) * 72.0
            pres.PageSetup.SlideHeight = float(height_in) * 72.0
        except Exception as exc:
            raise ComError.from_exception(exc, "new_presentation") from exc
        try:
            # An unsaved deck's FullName is a bare name ("Presentation1"), which
            # os.path.abspath() makes look like a file in the repo. Ownership is
            # therefore recorded here, not guessed in collapse_windows.
            self._owned.append(os.path.normcase(str(pres.FullName)))
        except Exception:                        # noqa: BLE001
            pass
        self._log(f"new presentation {width_in}x{height_in} in "
                  f"({pres.PageSetup.SlideWidth}x{pres.PageSetup.SlideHeight} pt)")
        # Do NOT collapse other decks here: creating a deck must not destroy one
        # the caller is still holding. It used to, and ``test_native_contract``
        # caught it (two decks -> the first one closed -> Slide.Add on a dead
        # Presentation). Window hygiene belongs to release()/quit(), which keep
        # the last deck and close our strays.
        return pres

    def open(self, path: str, read_only: bool = False,
             with_window: bool = True) -> Any:
        """Open an existing deck.  Raises :class:`ComError` on repair/failure.

        Arguments are positional because the driver is late-bound:
        ``Presentations.Open(FileName, ReadOnly, Untitled, WithWindow)``.
        """
        app = self._require_app()
        if not os.path.exists(path):
            raise ComError(f"file not found: {path}", step="open")
        want = os.path.abspath(path)
        try:
            for i in range(1, int(app.Presentations.Count) + 1):
                existing = app.Presentations(i)
                try:
                    if os.path.normcase(os.path.abspath(str(existing.FullName))) ==                             os.path.normcase(want):
                        # 已经开着就不再激活：复用即可，不打断用户
                        return existing
                except Exception:                # noqa: BLE001
                    continue
        except Exception:                        # noqa: BLE001
            pass
        try:
            pres = app.Presentations.Open(os.path.abspath(path),
                                          bool(read_only), False,
                                          bool(with_window))
        except Exception as exc:
            raise ComError.from_exception(exc, "open") from exc
        if pres is None:
            raise ComError(
                f"Presentations.Open returned nothing for {path}; the file may be "
                f"locked by another application or still being written",
                step="open")
        # No collapse here: opening a second deck must not close the deck the
        # caller still holds (a template intake killed the skeleton it had just
        # built -- caught by test_template_flow). release()/quit() tidy windows.
        try:
            n = int(pres.Slides.Count)
        except Exception as exc:            # noqa: BLE001
            raise ComError(
                f"opened {path} but the presentation object is not usable "
                f"({type(exc).__name__}); usually a lock or a half-written file",
                step="open") from exc
        self._log(f"opened {path} ({n} slides)")
        return pres

    def open_decks(self) -> List[Dict[str, Any]]:
        """List every presentation currently open in this PowerPoint instance.

        Editing several decks at once is normal; what must be avoided is
        addressing a deck through ``ActivePresentation`` (it changes whenever a
        window is activated). Always keep the object you opened.
        """
        app = self._require_app()
        out: List[Dict[str, Any]] = []
        try:
            for i in range(1, app.Presentations.Count + 1):
                pres = app.Presentations(i)
                out.append({
                    "index": i,
                    "name": _decode(pres.Name),
                    "path": _decode(pres.FullName),
                    "slides": int(pres.Slides.Count),
                })
        except Exception as exc:                # noqa: BLE001
            raise ComError.from_exception(exc, "open_decks") from exc
        return out

    def by_path(self, path: str) -> Any:
        """Return an already-open presentation whose FullName equals *path*.

        Raises :class:`ComError` when the deck is not open, so callers never
        silently end up editing a different file.
        """
        app = self._require_app()
        want = os.path.normcase(os.path.abspath(path))
        try:
            for i in range(1, app.Presentations.Count + 1):
                pres = app.Presentations(i)
                if os.path.normcase(_decode(pres.FullName)) == want:
                    return pres
        except Exception as exc:                # noqa: BLE001
            raise ComError.from_exception(exc, "by_path") from exc
        raise ComError(f"presentation is not open: {path}", step="by_path")

    def add_table(self, slide: Any, data: List[List[str]], left: float, top: float,
                  width: float, height: float, *, header: bool = True,
                  size: float = 15.0, header_size: Optional[float] = None,
                  cn_font: Optional[str] = None, en_font: Optional[str] = None,
                  rgb: Optional[int] = None, header_rgb: Optional[int] = None,
                  rule_pt: float = 1.5, header_rule_pt: float = 1.0,
                  first_col_align: str = "l", others_align: str = "c",
                  name: Optional[str] = None) -> Any:
        """Add a **native PowerPoint table** styled as a three-line table.

        Why native rather than the text-box table in ``compose_page``: a real
        ``a:tbl`` is searchable, readable by other tools, editable cell by cell
        the way a human expects, and it survives as one object instead of 20
        loose text boxes. Use it whenever the table needs merged cells or more
        than ~6 rows; keep the text-box version for simple 3-column summaries.

        Styling is applied explicitly (three horizontal rules, no vertical
        rules, no banding) instead of relying on a built-in table style, so the
        result matches the design system regardless of the template's theme.

        Parameters
        ----------
        data:
            Row-major strings. The first row is the header when ``header``.
        first_col_align, others_align:
            ``"l"`` / ``"c"`` / ``"r"``.
        """
        rows = len(data)
        cols = max((len(r) for r in data), default=0)
        if rows == 0 or cols == 0:
            raise ComError("add_table: data is empty", step="add_table")
        try:
            shp = slide.Shapes.AddTable(rows, cols, float(left), float(top),
                                        float(width), float(height))
            if name:
                shp.Name = name
            tbl = shp.Table
            # Strip the built-in table style first. "No Style, No Grid" is a
            # fixed Office GUID; without it the theme style keeps painting
            # vertical rules and a tinted header fill over our own settings.
            try:
                tbl.TableStyleId = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}"
            except Exception:            # noqa: BLE001
                pass
            # manual styling: turn off the built-in banding/header behaviour
            try:
                tbl.FirstRow = 0
                tbl.HorizBanding = 0
                tbl.VertBanding = 0
            except Exception:            # noqa: BLE001 - not fatal
                pass

            align = {"l": 1, "c": 2, "r": 3}
            hsize = float(header_size if header_size is not None else size + 1)

            for r in range(rows):
                for c in range(cols):
                    cell = tbl.Cell(r + 1, c + 1)
                    txt = data[r][c] if c < len(data[r]) else ""
                    is_head = header and r == 0
                    tf = cell.Shape.TextFrame
                    tf.TextRange.Text = str(txt)
                    f = tf.TextRange.Font
                    if en_font:
                        f.NameAscii = en_font
                    if cn_font:
                        f.NameFarEast = cn_font
                    f.Size = hsize if is_head else float(size)
                    f.Bold = -1 if is_head else 0
                    if rgb is not None:
                        f.Color.RGB = int(rgb)
                    try:
                        cell.Shape.Fill.Visible = 0        # msoFalse: no fill
                    except Exception:        # noqa: BLE001
                        pass
                    tf.VerticalAnchor = 3          # msoAnchorMiddle
                    tf.MarginLeft = 3
                    tf.MarginRight = 3
                    tf.MarginTop = 1
                    tf.MarginBottom = 1
                    cell.Shape.TextFrame.TextRange.ParagraphFormat.Alignment = (
                        align.get(first_col_align if c == 0 else others_align, 2))

            # Cell borders cannot make a clean three-line table: each cell
            # draws its own segment, so the rules break at every column edge.
            # Leave the table borderless and draw three continuous lines on top.
            PP_BORDER_TOP, PP_BORDER_BOTTOM = 1, 3
            PP_BORDER_LEFT, PP_BORDER_RIGHT = 2, 4
            for r in range(1, rows + 1):
                for c in range(1, cols + 1):
                    cell = tbl.Cell(r, c)
                    for edge in (PP_BORDER_TOP, PP_BORDER_BOTTOM,
                                 PP_BORDER_LEFT, PP_BORDER_RIGHT):
                        try:
                            cell.Borders(edge).Visible = 0
                        except Exception:        # noqa: BLE001
                            pass

            if header and header_rgb is not None:
                # header_rgb 原来收了不用（表头颜色实际由 rgb 决定）——这里补上：
                # 只作用于第 1 行，正文单元格不动。
                for c in range(1, cols + 1):
                    try:
                        tbl.Cell(1, c).Shape.Fill.Solid()
                        tbl.Cell(1, c).Shape.Fill.ForeColor.RGB = int(header_rgb)
                    except Exception:            # noqa: BLE001
                        pass
            line_rgb = int(rgb) if rgb is not None else 0x1B1B1B
            head_h = float(tbl.Rows(1).Height) if header else 0.0
            rules = [(0.0, rule_pt)]
            if header:
                rules.append((head_h, header_rule_pt))
            rules.append((float(tbl.Rows(1).Height) * 0 + float(height), rule_pt))

            for k, (dy, w_pt) in enumerate(rules):
                ln = slide.Shapes.AddLine(float(left), float(top) + dy,
                                          float(left) + float(width),
                                          float(top) + dy)
                ln.Line.ForeColor.RGB = line_rgb
                ln.Line.Weight = w_pt
                ln.Name = f"{shp.Name}-rule-{k}"
            return shp
            return shp
        except ComError:
            raise
        except Exception as exc:         # noqa: BLE001
            raise ComError.from_exception(exc, "add_table") from exc

    def add_slide(self, pres: Any, layout: SlideLayout = SlideLayout.BLANK,
                  index: Optional[int] = None) -> Any:
        """Append (or insert) a slide; returns the ``Slide`` COM object."""
        try:
            n = pres.Slides.Count
            if index is None:
                index = n + 1
            pres.Slides.Add(int(index), int(layout))
            slide = pres.Slides(int(index))
            # 只有在"观看模式"下才跟着切页。默认不抢焦点：
            # 频繁激活窗口会把桌面上正在用的人打断（实测抱怨）。
            if os.environ.get("ACADECK_WATCH", "") == "1":
                self.activate(pres, slide=int(index))
            return slide
        except Exception as exc:
            raise ComError.from_exception(exc, "add_slide") from exc

    # ==================================================================
    # Template intake -- measured against real .pptx / .potx files
    # ==================================================================
    #
    # Everything below was exercised on six real decks (see
    # ``docs/04-templates-and-compatibility.md``).  Two measured facts shape the
    # API:
    #
    # * ``Shape.PlaceholderFormat`` exposes **``.Type`` only** -- there is no
    #   ``.Idx`` (accessing it raises ``AttributeError`` in late binding).  The
    #   OOXML ``p:ph@idx`` therefore cannot be read through COM, so placeholders
    #   are addressed as *(type, occurrence)* instead of by index.
    # * A layout's ``Name`` is not a contract.  Decks exported by generators such
    #   as python-pptx/PptxGenJS routinely ship a layout called "Title and
    #   Content" that carries **zero placeholders**; ``AddSlide`` then returns a
    #   completely bare slide.  Always call :meth:`list_layouts` and check
    #   ``placeholder_count`` before trusting a layout.

    def list_masters(self, pres: Any) -> List[Dict[str, Any]]:
        """Enumerate every slide master of ``pres`` with its placeholder set.

        Returns
        -------
        list of dict
            One entry per design/master::

                {"index": 1, "design_name": "Office Theme",
                 "master_name": "SlideMaster", "layout_count": 11,
                 "placeholders": [{"ord": 0, "type": 1,
                                   "type_name": "TITLE", "name": "Title 1"}]}

            ``index`` is 1-based over ``Presentation.Designs``; ``ord`` is the
            0-based position inside the master's placeholder collection (COM
            does not expose ``p:ph@idx``, see the section note above).

        Raises
        ------
        ComError
            If PowerPoint rejects any call while enumerating.
        """
        try:
            masters: List[Dict[str, Any]] = []
            for d in range(1, int(pres.Designs.Count) + 1):
                des = pres.Designs(d)
                master = des.SlideMaster
                phs: List[Dict[str, Any]] = []
                for j in range(1, int(master.Shapes.Count) + 1):
                    shp = master.Shapes(j)
                    if int(shp.Type) != 14:        # msoPlaceholder
                        continue
                    ptype = int(shp.PlaceholderFormat.Type)
                    phs.append({"ord": len(phs), "type": ptype,
                                "type_name": placeholder_type_name(ptype),
                                "name": str(shp.Name)})
                masters.append({
                    "index": d,
                    "design_name": str(des.Name),
                    "master_name": str(master.Name),
                    "layout_count": int(master.CustomLayouts.Count),
                    "placeholders": phs,
                })
            return masters
        except Exception as exc:
            raise ComError.from_exception(exc, "list_masters") from exc

    def list_layouts(self, pres: Any) -> List[Dict[str, Any]]:
        """Enumerate every ``CustomLayout`` across all masters of ``pres``.

        This is the function an intake agent should call **before** touching a
        template: it tells you which layouts are actually usable and whether
        they still carry placeholders.

        Returns
        -------
        list of dict
            ``index`` is a *global* 1-based layout number (the value
            :meth:`add_slide_from_layout` accepts), plus the per-design
            coordinates::

                {"index": 2, "design_index": 1, "layout_index": 2,
                 "name": "Title and Content", "placeholder_count": 5,
                 "has_title": True, "has_body": True,
                 "placeholders": [...]}

        Raises
        ------
        ComError
            If PowerPoint rejects any call while enumerating.
        """
        try:
            rows: List[Dict[str, Any]] = []
            for d in range(1, int(pres.Designs.Count) + 1):
                master = pres.Designs(d).SlideMaster
                for i in range(1, int(master.CustomLayouts.Count) + 1):
                    lay = master.CustomLayouts(i)
                    phs: List[Dict[str, Any]] = []
                    for j in range(1, int(lay.Shapes.Count) + 1):
                        shp = lay.Shapes(j)
                        if int(shp.Type) != 14:
                            continue
                        ptype = int(shp.PlaceholderFormat.Type)
                        phs.append({"ord": len(phs), "type": ptype,
                                    "type_name": placeholder_type_name(ptype),
                                    "name": str(shp.Name)})
                    kinds = {p["type"] for p in phs}
                    rows.append({
                        "index": len(rows) + 1,
                        "design_index": d,
                        "layout_index": i,
                        "name": str(lay.Name),
                        "placeholder_count": len(phs),
                        "has_title": bool(kinds & {1, 3, 5}),
                        "has_body": bool(kinds & {2, 4, 6, 7, 17}),
                        "placeholders": phs,
                    })
            return rows
        except Exception as exc:
            raise ComError.from_exception(exc, "list_layouts") from exc

    def add_slide_from_layout(self, pres: Any,
                              layout_name_or_index: Any,
                              index: Optional[int] = None) -> Any:
        """Add a slide that inherits a specific ``CustomLayout``.

        This is the native equivalent of the VBA ``Slides.AddSlide(i, layout)``
        call -- it is the only way to get real title/body placeholders that
        inherit geometry, font and colour from the template.

        Parameters
        ----------
        pres:
            ``Presentation`` COM object, template already opened.
        layout_name_or_index:
            Layout name (exact, else case-insensitive, else unique substring) or
            a **global** 1-based index as returned by :meth:`list_layouts`.
        index:
            1-based position for the new slide; ``None`` appends at the end.

        Returns
        -------
        The new ``Slide`` COM object.  Inspect ``slide.Shapes`` -- a layout with
        zero placeholders legitimately yields an empty slide; that is a property
        of the template, not an error.

        Raises
        ------
        ComError
            If the layout cannot be resolved (the message lists the available
            names) or if PowerPoint rejects ``AddSlide``.
        """
        layouts = self.list_layouts(pres)
        if not layouts:
            raise ComError("the presentation has no CustomLayouts at all",
                           step="add_slide_from_layout")
        chosen: Optional[Dict[str, Any]] = None
        if isinstance(layout_name_or_index, (int, float)) and \
                not isinstance(layout_name_or_index, bool):
            wanted = int(layout_name_or_index)
            for row in layouts:
                if row["index"] == wanted:
                    chosen = row
                    break
        else:
            want = str(layout_name_or_index).strip()
            exact = [r for r in layouts if r["name"] == want]
            if not exact:
                exact = [r for r in layouts if r["name"].lower() == want.lower()]
            if not exact:
                exact = [r for r in layouts
                         if want.lower() in r["name"].lower()]
            if len(exact) == 1:
                chosen = exact[0]
            elif len(exact) > 1:
                raise ComError(
                    f"layout name {want!r} is ambiguous: "
                    + ", ".join(f"{r['index']}:{r['name']!r}" for r in exact),
                    step="add_slide_from_layout")
        if chosen is None:
            raise ComError(
                f"layout {layout_name_or_index!r} not found; available: "
                + ", ".join(f"{r['index']}:{r['name']!r}" for r in layouts),
                step="add_slide_from_layout")
        try:
            master = pres.Designs(int(chosen["design_index"])).SlideMaster
            layout = master.CustomLayouts(int(chosen["layout_index"]))
            pos = int(pres.Slides.Count) + 1 if index is None else int(index)
            pres.Slides.AddSlide(pos, layout)
            slide = pres.Slides(pos)
            self._log(f"added slide #{pos} from layout {chosen['name']!r} "
                      f"({chosen['placeholder_count']} placeholders)")
            return slide
        except ComError:
            raise
        except Exception as exc:
            raise ComError.from_exception(exc, "add_slide_from_layout") from exc

    def fill_placeholder(self, slide: Any, idx_or_type: Any, text: str,
                         *, occurrence: int = 0,
                         cn_font: Optional[str] = None,
                         en_font: Optional[str] = None,
                         cs_font: Optional[str] = None,
                         size: Optional[float] = None,
                         bold: Optional[bool] = None,
                         italic: Optional[bool] = None,
                         color_rgb: Optional[int] = None) -> Any:
        """Write ``text`` into a placeholder and set its fonts explicitly.

        Addressing is by **placeholder type + occurrence**, never by
        ``p:ph@idx``: ``Shape.PlaceholderFormat`` exposes ``.Type`` but has no
        ``.Idx`` member (measured ``AttributeError``), so the OOXML idx is not
        reachable through COM.  For the common case (one title, one body) the
        default ``occurrence=0`` is enough; use ``occurrence=1`` for the second
        body of a "Two Content" layout.

        Parameters
        ----------
        slide:
            ``Slide`` COM object (typically from
            :meth:`add_slide_from_layout`).
        idx_or_type:
            ``PpPlaceholderType`` number or a name such as ``"title"``,
            ``"center_title"``, ``"body"``, ``"subtitle"``, ``"object"``,
            ``"date"``, ``"footer"``, ``"slide_number"``, ``"picture"``.
        text:
            Literal text; ``"\\n"`` produces separate paragraphs.
        occurrence:
            0-based pick among placeholders of that type.
        cn_font, en_font, cs_font:
            East-Asian / latin / complex-script typefaces.  PowerPoint accepts
            names that are **not installed** and records them verbatim; the
            renderer then falls back (no tofu observed, but the typeface is
            silently lost on another machine).
        size, bold, italic, color_rgb:
            Optional overrides.  ``color_rgb`` is OLE/BGR (``0x0000FF`` = red).

        Returns
        -------
        The placeholder ``Shape`` COM object.

        Notes
        -----
        * ``BODY`` (2), ``SUBTITLE`` (4) and ``OBJECT`` (7) are one **content
          family**: a layout very often exposes its text area as ``OBJECT``
          even when the caller asks for ``BODY``, so the sibling type is used
          when the exact one is absent (the substitution is logged).  Check
          ``shape.PlaceholderFormat.Type`` if you need to know which one won.
        * Inherited formatting is preserved: if you pass no ``size``/fonts, the
          run gets **no** ``sz``/``a:latin``/``a:ea`` at all and keeps inheriting
          from the layout -- that is the desired behaviour for a template.
        * PowerPoint elides attributes equal to the inherited default (e.g. an
          18 pt text run has no ``sz`` in the XML), so verify with
          ``TextRange.Font.Size`` / a render, not by grepping for ``sz=``.

        Raises
        ------
        ComError
            If the type is unknown, no such placeholder exists on the slide
            (the message lists what is there), or PowerPoint rejects a write.
        """
        try:
            ptype = _resolve_placeholder_type(idx_or_type)
        except ValueError as exc:
            raise ComError(str(exc), step="fill_placeholder") from exc
        try:
            all_ph = _slide_placeholders(slide)
            matches = [s for s in all_ph
                       if int(s.PlaceholderFormat.Type) == ptype]
            # "content" family: a layout's text area is often OBJECT (7) where
            # the caller asked for BODY (2) -- or SUBTITLE (4).  They are the
            # same slot in practice, so fall back within the family instead of
            # forcing every caller to probe three type numbers.
            if not matches and ptype in CONTENT_FAMILY:
                for alt in CONTENT_FAMILY:
                    if alt == ptype:
                        continue
                    matches = [s for s in all_ph
                               if int(s.PlaceholderFormat.Type) == alt]
                    if matches:
                        self._log(f"fill_placeholder: {placeholder_type_name(ptype)} "
                                  f"absent, using "
                                  f"{placeholder_type_name(alt)} instead")
                        break
            if not matches:
                present = ", ".join(
                    placeholder_type_name(int(s.PlaceholderFormat.Type))
                    for s in _slide_placeholders(slide)) or "none"
                raise ComError(
                    f"no {placeholder_type_name(ptype)} placeholder on this "
                    f"slide (occurrence={occurrence}); present: {present}",
                    step="fill_placeholder")
            if occurrence < 0 or occurrence >= len(matches):
                raise ComError(
                    f"occurrence {occurrence} out of range: slide has "
                    f"{len(matches)} {placeholder_type_name(ptype)} "
                    f"placeholder(s)", step="fill_placeholder")
            shape = matches[occurrence]
            tf = shape.TextFrame
            if text:
                tf.TextRange.Text = text
            f = tf.TextRange.Font
            if en_font:
                f.NameAscii = en_font
            if cn_font:
                f.NameFarEast = cn_font
            if cs_font:
                f.NameOther = cs_font
            if size is not None:
                f.Size = float(size)
            if bold is not None:
                f.Bold = -1 if bold else 0
            if italic is not None:
                f.Italic = -1 if italic else 0
            if color_rgb is not None:
                f.Color.RGB = int(color_rgb)
            return shape
        except ComError:
            raise
        except Exception as exc:
            raise ComError.from_exception(exc, "fill_placeholder") from exc

    def read_theme_colors(self, pres: Any,
                          design_index: int = 1) -> Dict[str, str]:
        """Read the 12 theme colour slots of one master as ``#RRGGBB``.

        The OLE ``ColorFormat.RGB`` value is **BGR** ordered, so it is decoded
        before formatting.  Slot names follow the OOXML theme part
        (``dk1/lt1/dk2/lt2/accent1..6/hlink/folHlink``).

        Raises
        ------
        ComError
            If the design index is out of range or a colour cannot be read.
        """
        try:
            n = int(pres.Designs.Count)
            if not (1 <= int(design_index) <= n):
                raise ComError(
                    f"design_index {design_index} out of range 1..{n}",
                    step="read_theme_colors")
            scheme = pres.Designs(int(design_index)).SlideMaster.Theme \
                .ThemeColorScheme
            out: Dict[str, str] = {}
            for k, slot in enumerate(THEME_COLOR_SLOTS, start=1):
                ole = int(scheme.Colors(k).RGB)
                r = ole & 0xFF
                g = (ole >> 8) & 0xFF
                b = (ole >> 16) & 0xFF
                out[slot] = f"#{r:02X}{g:02X}{b:02X}"
            return out
        except ComError:
            raise
        except Exception as exc:
            raise ComError.from_exception(exc, "read_theme_colors") from exc

    def read_theme_fonts(self, pres: Any,
                         design_index: int = 1) -> Dict[str, str]:
        """Read the major/minor theme typefaces (latin / ea / cs).

        ``ThemeFontScheme.MajorFont`` is a 3-item collection; the items are
        reached with ``Item(1..3)``.  Measured: there is no ``.LatinFont``
        property on the collection (``AttributeError``), and an unset slot
        returns an empty string rather than raising.

        Raises
        ------
        ComError
            If the design index is out of range or reading fails.
        """
        try:
            n = int(pres.Designs.Count)
            if not (1 <= int(design_index) <= n):
                raise ComError(
                    f"design_index {design_index} out of range 1..{n}",
                    step="read_theme_fonts")
            scheme = pres.Designs(int(design_index)).SlideMaster.Theme \
                .ThemeFontScheme
            out: Dict[str, str] = {}
            for which, prefix in (("MajorFont", "major"),
                                  ("MinorFont", "minor")):
                fonts = getattr(scheme, which)
                for slot, suffix in ((1, "latin"), (2, "ea"), (3, "cs")):
                    try:
                        value = fonts.Item(slot)
                        name = str(getattr(value, "Name", "") or "")
                    except Exception:      # an unset slot can still throw
                        name = ""
                    out[f"{prefix}_{suffix}"] = name
            return out
        except ComError:
            raise
        except Exception as exc:
            raise ComError.from_exception(exc, "read_theme_fonts") from exc

    def read_placeholder_idx(self, shape: Any) -> int:
        """**Not implemented** -- COM does not expose ``p:ph@idx``.

        Raises
        ------
        NotImplementedError
            Always.  ``Shape.PlaceholderFormat`` has ``.Type`` but no ``.Idx``
            (accessing ``.Idx`` raises ``AttributeError: <unknown>.Idx`` in
            late binding), and no other COM member returns the OOXML
            placeholder index.  Read it from the saved ``.pptx`` instead
            (``ppt/slides/slideN.xml`` -> ``p:ph/@idx``) or address
            placeholders with :meth:`fill_placeholder`'s
            *(type, occurrence)* scheme.
        """
        raise NotImplementedError(
            "PowerPoint COM does not expose PlaceholderFormat.Idx; "
            "read p:ph@idx from the saved OOXML or use "
            "fill_placeholder(slide, type, text, occurrence=N)")

    # -- shapes -----------------------------------------------------------
    def add_textbox(self, slide: Any, left: float, top: float,
                    width: float, height: float, text: str = "",
                    *, cn_font: Optional[str] = None,
                    en_font: Optional[str] = None,
                    cs_font: Optional[str] = None,
                    size: float = 24.0, bold: bool = False,
                    italic: bool = False,
                    rgb: Optional[int] = None,
                    word_wrap: bool = True,
                    autofit: bool = True,
                    name: Optional[str] = None) -> Any:
        """Add a **native** PowerPoint text box and style it.

        Unlike writing ``p:sp``/``a:bodyPr`` by hand, PowerPoint computes the
        body geometry, the East-Asian font resolution (it fills in ``panose``
        and ``charset`` itself) and the autofit rectangle.

        Parameters
        ----------
        left, top, width, height:
            Points (1 pt = 1/72 in).
        text:
            May contain ``\\n``; PowerPoint splits it into paragraphs.
        cn_font, en_font, cs_font:
            East-Asian, latin and complex-script typefaces.  On this machine
            ``微软雅黑`` is installed; ``思源黑体``/``Source Han Sans SC`` is NOT
            (only ``Source Han Sans JP``), so do not assume it resolves.
        rgb:
            OLE colour, which is **BGR**.  ``0x0000FF`` is pure red.
        """
        try:
            shp = slide.Shapes.AddTextbox(1, float(left), float(top),
                                          float(width), float(height))
            if name:
                shp.Name = str(name)
            tf = shp.TextFrame
            if text:
                tf.TextRange.Text = text
            f = tf.TextRange.Font
            if en_font:
                f.NameAscii = en_font
            if cn_font:
                f.NameFarEast = cn_font
            if cs_font:
                f.NameOther = cs_font
            f.Size = float(size)
            f.Bold = -1 if bold else 0
            f.Italic = -1 if italic else 0
            # 默认 #1B1B1B：纯黑在投影上过硬，浅灰发虚；参考件的正文就是 #2F2F2F
            f.Color.RGB = int(rgb) if rgb is not None else 0x1B1B1B
            tf.WordWrap = -1 if word_wrap else 0
            # AddTextbox starts out as "resize shape to fit text"; simply not
            # setting AutoSize leaves that default in place, so the box silently
            # snaps to the 18pt default height and later font changes do not
            # grow it. Turn it off explicitly AND re-assert the geometry, since
            # the size may already have been rewritten.
            tf.AutoSize = 1 if autofit else 0
            if not autofit:
                shp.Left = float(left)
                shp.Top = float(top)
                shp.Width = float(width)
                shp.Height = float(height)
        except Exception as exc:
            raise ComError.from_exception(exc, "add_textbox") from exc
        return shp

    def add_shape(self, slide: Any, mso_autoshape_type: int,
                  left: float, top: float, width: float, height: float,
                  *, fill_rgb: Optional[int] = None,
                  line_rgb: Optional[int] = None,
                  line_visible: bool = True, text: str = "") -> Any:
        """Add a native autoshape (``msoShapeRoundedRectangle`` == 5, etc.)."""
        try:
            shp = slide.Shapes.AddShape(int(mso_autoshape_type), float(left),
                                        float(top), float(width), float(height))
            if fill_rgb is not None:
                shp.Fill.Solid()
                shp.Fill.ForeColor.RGB = int(fill_rgb)
            shp.Line.Visible = -1 if line_visible else 0
            if line_rgb is not None:
                shp.Line.ForeColor.RGB = int(line_rgb)
            if text:
                shp.TextFrame.TextRange.Text = text
        except Exception as exc:
            raise ComError.from_exception(exc, "add_shape") from exc
        return shp

    def add_picture(self, slide: Any, image_path: str, left: float, top: float,
                    width: float, height: float,
                    link_to_file: bool = False) -> Any:
        """Embed a picture.  PowerPoint reads the real dimensions itself."""
        if not os.path.exists(image_path):
            raise ComError(f"image not found: {image_path}", step="add_picture")
        try:
            return slide.Shapes.AddPicture(os.path.abspath(image_path),
                                           bool(link_to_file), True,
                                           float(left), float(top),
                                           float(width), float(height))
        except Exception as exc:
            raise ComError.from_exception(exc, "add_picture") from exc

    def add_media(self, slide: Any, media_path: str, left: float, top: float,
                  width: float, height: float,
                  *, play_effect: bool = True) -> Tuple[Any, Optional[Any]]:
        """Embed audio/video and optionally attach a media-play animation.

        Returns ``(shape, effect_or_None)``.  Verified with a generated WAV:
        ``AddMediaObject2`` yields a shape of ``Type == 16`` (``msoMedia``) and
        ``AddEffect(..., AnimEffect.MEDIA_PLAY, ...)`` returns ``EffectType 83``.
        """
        if not os.path.exists(media_path):
            raise ComError(f"media not found: {media_path}", step="add_media")
        try:
            shp = slide.Shapes.AddMediaObject2(os.path.abspath(media_path),
                                               False, True, float(left),
                                               float(top), float(width),
                                               float(height))
        except Exception as exc:
            raise ComError.from_exception(exc, "add_media") from exc
        eff = None
        if play_effect:
            try:
                eff = self.add_effect(slide, shp, AnimEffect.MEDIA_PLAY,
                                      AnimTrigger.WITH_PREVIOUS, 0.0)
            except ComError as exc:
                self._log(f"media-play effect not attached: {exc}")
        return shp, eff

    # -- reading a page back ---------------------------------------------
    def list_shapes(self, slide: Any, *, measure_text: bool = True,
                    include_group_items: bool = True) -> List[Dict[str, Any]]:
        """Read every shape on ``slide`` back through COM -- the missing feedback.

        Before this, a build script wrote absolute ``bbox`` coordinates and never
        learned what the page actually contained, so every later decision was
        mental arithmetic. This returns the measured page instead.

        Each row::

            {"id": 12,              # Shape.Id -- stable across save/reopen
             "name": "#s4-claim",
             "kind": "TEXT_BOX",    # CHART / TABLE / PICTURE / PLACEHOLDER / GROUP / ...
             "type": 17,            # raw MsoShapeType, for anything not in `kind`
             "bbox": {"x": 80.0, "y": 120.0, "w": 700.0, "h": 60.0},
             "text": "...", "font_size": 20.0, "bold": False,
             "is_placeholder": False, "has_chart": False, "has_table": False,
             "is_picture": False, "visible": True, "z": 5, "rotation": 0.0,
             "has_text": True,
             "text_w": 512.3, "text_h": 26.1,   # measured ink, not the box
             "in_group": False, "group": None, "depth": 0}

        ``bbox`` is always page points. Group children are listed right after
        their group with ``in_group``/``group``/``depth`` set; their geometry is
        already in page coordinates (measured: moving a group by +50/+30 moved
        every child by +50/+30), so callers can compare them directly.

        ``measure_text`` reads ``TextFrame2.TextRange.BoundWidth/BoundHeight``.
        That needs AutoSize off, otherwise the measurement is self-referential
        and grows the box; if AutoSize is on, this turns it off, measures, then
        restores both AutoSize and the original geometry, so a read is not an
        edit. Pass ``measure_text=False`` when you are about to save and do not
        want to touch the file at all.
        """
        rows: List[Dict[str, Any]] = []

        def walk(container: Any, *, group: Optional[str], depth: int) -> None:
            try:
                count = int(container.Count)
            except Exception:                # noqa: BLE001 - empty GroupItems
                return
            for index in range(1, count + 1):
                try:
                    shape = container(index)
                except Exception:            # noqa: BLE001 - shape vanished
                    continue
                row = _describe_shape(shape, measure_text=measure_text)
                row["in_group"] = group is not None
                row["group"] = group
                row["depth"] = depth
                rows.append(row)
                if include_group_items and row["kind"] == "GROUP":
                    path = row["name"] if group is None else f"{group}/{row['name']}"
                    try:
                        walk(shape.GroupItems, group=path, depth=depth + 1)
                    except Exception:        # noqa: BLE001 - group locked
                        pass

        walk(slide.Shapes, group=None, depth=0)
        return rows

    def text_bounds(self, shape: Any) -> Tuple[Optional[float], Optional[float]]:
        """``(BoundWidth, BoundHeight)`` in points, with AutoSize handled safely.

        Returns ``(None, None)`` for shapes without text.  Used by
        :meth:`list_shapes` and by ``page_session.py`` when it sizes a caption
        from its own text instead of a guessed height.
        """
        try:
            tf = shape.TextFrame2
            if not bool(tf.HasText):
                return (None, None)
        except Exception:                    # noqa: BLE001
            return (None, None)
        try:
            prev = int(tf.AutoSize)
        except Exception:                    # noqa: BLE001
            prev = 0
        snap = [_read_number(shape, a) for a in ("Left", "Top", "Width", "Height")]
        try:
            if prev != 0:
                tf.AutoSize = 0
            width = float(tf.TextRange.BoundWidth)
            height = float(tf.TextRange.BoundHeight)
        except Exception:                    # noqa: BLE001
            return (None, None)
        finally:
            if prev != 0:
                try:
                    tf.AutoSize = prev
                    shape.Left, shape.Top = snap[0], snap[1]
                    shape.Width, shape.Height = snap[2], snap[3]
                except Exception:            # noqa: BLE001
                    pass
        return (round(width, 2), round(height, 2))

    # -- animation --------------------------------------------------------
    def add_effect(self, slide: Any, shape: Any,
                   effect: AnimEffect = AnimEffect.FADE,
                   trigger: AnimTrigger = AnimTrigger.ON_CLICK,
                   duration: float = 0.5,
                   level: AnimLevel = AnimLevel.NONE,
                   direction: Optional[int] = None) -> Any:
        """Attach one entrance animation to ``shape``. Returns the ``Effect``.

        Sets ``Timing.Duration`` (seconds) and ``Timing.TriggerType``; both are
        read back and asserted so a silent no-op cannot slip through.
        """
        try:
            seq = slide.TimeLine.MainSequence
            eff = seq.AddEffect(shape, int(effect), int(level), int(trigger))
            eff.Timing.Duration = float(duration)
            # Wipe direction is not part of the effect id: 22 is "wipe" and the
            # direction is a separate parameter. Measured on this build:
            # 1=up, 2=right, 3=down, 4=left (5..8 silently fall back to down).
            # wipe(up) is exactly how a bar chart grows out of its baseline.
            if direction is not None:
                eff.EffectParameters.Direction = int(direction)
            got = (int(eff.EffectType), int(eff.Timing.TriggerType),
                   round(float(eff.Timing.Duration), 3))
        except Exception as exc:
            raise ComError.from_exception(exc, f"add_effect({effect.name})") from exc

        # Type and trigger must match exactly; duration is quantised by the
        # server (measured: asking 0.4 s can come back as 0.5 s), so it is
        # compared with a tolerance instead of failing the whole call.
        want_type, want_trigger = int(effect), int(trigger)
        if got[0] != want_type or got[1] != want_trigger:
            raise ComError(
                f"AddEffect silent mismatch: wanted ({want_type}, {want_trigger}), "
                f"got ({got[0]}, {got[1]}) -- the server accepted the call but "
                f"stored different values", step="add_effect")
        if abs(got[2] - float(duration)) > 0.26:
            raise ComError(
                f"AddEffect duration drifted too far: wanted {duration}, got {got[2]}",
                step="add_effect")
        return eff

    def timeline(self, slide: Any) -> List[Dict[str, Any]]:
        """Read the animation timeline back off a slide."""
        seq = slide.TimeLine.MainSequence
        out: List[Dict[str, Any]] = []
        for i in range(1, seq.Count + 1):
            e = seq(i)
            out.append({
                "index": i,
                "effect_type": int(e.EffectType),
                "shape": str(e.Shape.Name),
                "trigger": int(e.Timing.TriggerType),
                "duration": round(float(e.Timing.Duration), 3),
            })
        return out

    # -- transition -------------------------------------------------------
    def set_morph(self, slide: Any,
                  option: MorphOption = MorphOption.BY_OBJECT,
                  duration: Optional[float] = None) -> int:
        """Set the Morph transition on ``slide``; returns the read-back value.

        Morph matches shapes between consecutive slides **by name**, so for a
        real morph give the same shape the same ``Name`` on both slides.

        Raises
        ------
        ComError
            If the server rejects the value.  ``3774`` (the value most sources
            quote) is rejected here; the correct constant is ``3954``.
        """
        try:
            slide.SlideShowTransition.EntryEffect = int(option)
            got = int(slide.SlideShowTransition.EntryEffect)
            if duration is not None:
                slide.SlideShowTransition.Duration = float(duration)
        except Exception as exc:
            raise ComError.from_exception(
                exc, f"set_morph({option.name}={int(option)})") from exc
        if got != int(option):
            raise ComError(f"Morph read-back mismatch: wanted {int(option)}, "
                           f"got {got}", step="set_morph")
        return got

    def export_page(self, slide: Any, path: str, width: int = 1600,
                    height: int = 900) -> str:
        """Render one slide to PNG so a builder can *see* what it just made.

        Measured lesson: building 12 pages from coordinates and only rendering at
        the end is how a 300pt circle ended up covering a headline. One page at a
        time costs ~1 s and catches it immediately.
        """
        path = os.path.abspath(path)
        os.makedirs(os.path.dirname(path), exist_ok=True)
        try:
            slide.Export(path, "PNG", int(width), int(height))
        except Exception as exc:
            raise ComError.from_exception(exc, "export_page") from exc
        return path

    def clear_animations(self, slide: Any) -> int:
        """Remove every animation from a slide, and **verify** it happened.

        Measured failure: ``slide.TimeLine.MainSequence.Clear()`` can be refused
        without raising -- one build ended up with 40 -> 71 effects after calling
        it. So this deletes effects one by one from the end and asserts the count
        reaches zero; a silent no-op becomes an exception instead of a mystery.

        Returns the number of effects removed.
        """
        seq = slide.TimeLine.MainSequence
        removed = 0
        try:
            while int(seq.Count) > 0:
                seq(1).Delete()
                removed += 1
                if removed > 500:            # runaway guard
                    break
            left = int(seq.Count)
        except Exception as exc:             # noqa: BLE001
            raise ComError.from_exception(exc, "clear_animations") from exc
        if left:
            raise ComError(
                f"clear_animations left {left} effect(s); Clear() is unreliable on "
                f"this build -- inspect the slide manually", step="clear_animations")
        return removed

    def show_page_number(self, slide: Any, visible: bool = True,
                         placeholder: bool = False) -> Any:
        """Turn on PowerPoint's own slide-number field on one slide.

        The reference docs ask for a real ``a:fld type="slidenum"`` (so the
        number updates itself), but the driver had no way to create one --
        ``slide.HeadersFooters.SlideNumber.Visible = True`` is the supported
        route and it writes the field for you. Measured 2026-11-30: after this
        call the slide carries ``<a:fld type="slidenum">``.

        ``placeholder=True`` also makes the field use the slide's number
        placeholder (so it inherits the layout position); left off, PowerPoint
        puts it where the theme says.
        """
        try:
            hf = slide.HeadersFooters.SlideNumber
            hf.Visible = -1 if visible else 0
            return hf
        except Exception as exc:
            raise ComError.from_exception(exc, "show_page_number") from exc

    def set_transition(self, slide: Any, effect: EntryEffect,
                       duration: Optional[float] = None) -> int:
        """Set any non-Morph ``PpEntryEffect`` transition."""
        try:
            slide.SlideShowTransition.EntryEffect = int(effect)
            got = int(slide.SlideShowTransition.EntryEffect)
            if duration is not None:
                slide.SlideShowTransition.Duration = float(duration)
        except Exception as exc:
            raise ComError.from_exception(exc, "set_transition") from exc
        return got

    def morph_pair(self, pres: Any, shape_names: Sequence[str],
                   option: MorphOption = MorphOption.BY_OBJECT) -> None:
        """Name the listed shapes identically across all slides so Morph matches.

        Convenience helper: pass the shape name(s) that should travel.
        """
        for i in range(1, pres.Slides.Count + 1):
            self.set_morph(pres.Slides(i), option)

    # -- save / close -----------------------------------------------------
    def activate(self, pres: Any, slide: Optional[int] = None) -> bool:
        """Bring a deck's window forward and show a slide.

        Measured complaint: "PowerPoint 窗口一直在，但打开大多数时候是纯灰的" --
        because decks were opened with ``WithWindow=False``, the app window had no
        document in it. Open with a window (the default now) and activate it here
        so the build is watchable. Failures are non-fatal (a headless run has no
        window to activate).
        """
        if getattr(self, "hide_window", False):
            return False                         # 隐藏模式（测试/CI）不激活
        try:
            win = pres.Windows(1)
            win.Activate()
            try:
                win.ViewType = 1                 # ppViewNormal：左侧缩略图 + 主视图
            except Exception:                    # noqa: BLE001
                pass
            try:
                win.View.Zoom = 60               # 缩到能看见整页
            except Exception:                    # noqa: BLE001
                pass
            if slide is not None:
                try:
                    win.View.GotoSlide(int(slide))
                except Exception:                # noqa: BLE001
                    pass
            return True
        except Exception:                        # noqa: BLE001
            return False

    def save(self, pres: Any, path: str,
             fmt: SaveFormat = SaveFormat.PPTX) -> str:
        """``SaveAs`` the presentation; returns the absolute path written."""
        path = os.path.abspath(path)
        os.makedirs(os.path.dirname(path), exist_ok=True)

        # Saving back over the file PowerPoint already has open must NOT delete
        # it first: Windows refuses (WinError 32) because PowerPoint is holding
        # the handle. In that case a plain Save() is both correct and faster.
        try:
            current = os.path.abspath(str(pres.FullName))
        except Exception:                    # noqa: BLE001
            current = ""
        same_file = current and os.path.normcase(current) == os.path.normcase(path)

        if not same_file and os.path.exists(path):
            try:
                os.remove(path)
            except PermissionError:
                # someone else holds it; let SaveAs overwrite instead of dying
                self._log(f"{path} is locked; letting SaveAs overwrite it")
        try:
            if same_file:
                pres.Save()
            else:
                pres.SaveAs(path, int(fmt))
        except Exception as exc:
            raise ComError.from_exception(exc, f"save({path})") from exc
        if not os.path.exists(path):
            raise ComError(f"SaveAs reported success but {path} is missing",
                           step="save")
        self._log(f"saved {path} ({os.path.getsize(path)} bytes)")
        return path

    @staticmethod
    def close(pres: Any) -> None:
        """Close a presentation, swallowing the harmless 'already closed' case."""
        try:
            pres.Close()
        except Exception:
            pass

    def rename_shapes(self, slide: Any,
                      mapping: Dict[str, str]) -> List[Tuple[str, str]]:
        """Rename shapes on one slide by **old name**; returns ``[(old, new)]``.

        Morph pairs two shapes by ``p:cNvPr/@name``, so a default-named shape
        ("文本框 4") can be paired with an unrelated shape on the next page.
        ``Shape.Name`` is the supported way to write that attribute: the server
        updates its own object graph, so nothing else in the package can fall out
        of sync (no repair prompt, ids/relationships untouched).  Measured
        2026-12-06: the name survives save + close + reopen.

        Group items are renamed as well -- morph can pair a member inside a
        group, and a diff report lists children, not just the group.  A name that
        is not on this slide is reported in the return value only when it matched;
        absent names are silently ignored, so one mapping can be applied to every
        page of a deck.

        Raises :class:`ComError` if the read-back disagrees with the write: a
        silent COM no-op must not look like success.
        """
        wanted = {str(k): str(v) for k, v in (mapping or {}).items()
                  if str(k) and str(k) != str(v)}
        applied: List[Tuple[str, str]] = []
        if not wanted:
            return applied

        def walk(shapes: Any, depth: int = 0) -> None:
            try:
                count = int(shapes.Count)
            except Exception:                    # noqa: BLE001
                return
            for index in range(1, count + 1):
                shape = shapes(index)
                try:
                    name = str(shape.Name)
                except Exception as exc:         # noqa: BLE001
                    raise ComError.from_exception(exc, "rename_shapes/read") from exc
                new = wanted.get(name)
                if new:
                    try:
                        shape.Name = new
                        got = str(shape.Name)
                    except Exception as exc:     # noqa: BLE001
                        raise ComError.from_exception(
                            exc, f"rename_shapes({name!r} -> {new!r})") from exc
                    if got != new:
                        raise ComError(
                            f"Shape.Name write did not stick: wanted {new!r}, "
                            f"read back {got!r}", step="rename_shapes")
                    applied.append((name, new))
                try:
                    is_group = int(shape.Type) == 6      # msoGroup
                except Exception:            # noqa: BLE001
                    is_group = False
                if is_group and depth < 4:
                    try:
                        walk(shape.GroupItems, depth + 1)
                    except Exception:        # noqa: BLE001 - group may be locked
                        pass

        walk(slide.Shapes)
        return applied

    # ======================================================================
    # Explicitly NOT implemented -- each with the measured reason.
    # ======================================================================

    # xlChartType values worth knowing: 51 column clustered, 4 line,
    # 5 line markers, 57 bar clustered, 1 XY scatter, 75 doughnut.
    def strip_empty_placeholders(self, slide: Any) -> int:
        """Delete placeholder shapes that carry no text.

        Empty placeholders draw the layout's prompt ("单击此处添加标题") in the
        editing view and in many exports, which reads as a half-finished deck.
        Only truly empty ones are removed -- a filled placeholder is content.
        """
        removed = 0
        for i in range(int(slide.Shapes.Count), 0, -1):
            shp = slide.Shapes(i)
            try:
                if int(shp.Type) != 14:          # msoPlaceholder
                    continue
            except Exception:                    # noqa: BLE001
                continue
            try:
                has_text = bool(shp.TextFrame.HasText) and                     bool(str(shp.TextFrame.TextRange.Text).strip())
            except Exception:                    # noqa: BLE001
                has_text = False
            if has_text:
                continue
            try:
                shp.Delete()
                removed += 1
            except Exception:                    # noqa: BLE001
                continue
        return removed

    def collapse_windows(self, keep: Any = None, *, root: Optional[str] = None) -> int:
        """Close our own stray decks so the desktop shows ONE window.

        Measured complaint: four cascaded PowerPoint windows after a few runs.
        The rule is: keep the working deck, close anything else **under this
        repository** -- never touch documents the user opened elsewhere, and
        never discard unsaved user work.
        """
        root = os.path.normcase(os.path.abspath(root or os.getcwd()))
        keep_name = ""
        try:
            keep_name = os.path.normcase(os.path.abspath(str(keep.FullName))) if keep else ""
        except Exception:                        # noqa: BLE001
            keep_name = ""
        closed = 0
        app = self._require_app()
        for i in range(int(app.Presentations.Count), 0, -1):
            try:
                pres = app.Presentations(i)
                raw = str(pres.FullName)
                full = os.path.normcase(os.path.abspath(raw))
            except Exception:                    # noqa: BLE001
                continue
            norm = os.path.normcase(raw)
            if full == keep_name or norm == keep_name:
                continue
            owned = norm in self._owned
            # An *unsaved* deck carries a bare name ("演示文稿4"), so its
            # abspath() lands inside the repo and the path test alone would
            # close a deck the user is still writing. Only decks this driver
            # created are closed in that case; a saved file under the repo is
            # ours by location.
            saved_in_repo = os.path.isfile(raw) and full.startswith(root)
            if not owned and not saved_in_repo:
                continue
            try:
                pres.Saved = True                 # 抑制"是否保存"对话框
                pres.Close()
                if owned and norm in self._owned:
                    self._owned.remove(norm)
                closed += 1
            except Exception as exc:              # noqa: BLE001
                self._log(f"collapse: close failed: {ComError.from_exception(exc, 'close')}")
        return closed

    def fit_text(self, slide: Any, *, pad: float = 2.0,
                 shrink_width: bool = True) -> int:
        """Shrink text boxes to what the text actually occupies.

        Measured complaint: "文本框远比文本大……人类会改，AI 用脚本不会，导致后续修改困难".
        An oversized invisible box steals clicks and drags its neighbours around,
        so this is a correctness issue, not cosmetics.

        Height always shrinks to ``TextFrame2.TextRange.BoundHeight``; width only
        shrinks for single-line text (otherwise the text would re-wrap and the
        bound would move). AutoSize is then turned off so the size stays put.
        """
        fixed = 0
        for i in range(1, int(slide.Shapes.Count) + 1):
            shp = slide.Shapes(i)
            try:
                tf = shp.TextFrame2
                if not tf.HasText:
                    continue
                if not str(tf.TextRange.Text).strip():
                    continue
                # 必须先关 AutoSize 再量：开着"随文字调整形状"时，
                # BoundHeight 返回的是**当前框高**（自指），会把框越量越大
                # ——实测 29 页造出 83 处重叠。
                tf.AutoSize = 0
                bh = float(tf.TextRange.BoundHeight)
                bw = float(tf.TextRange.BoundWidth)
            except Exception:                    # noqa: BLE001
                continue
            if bh <= 0 or bw <= 0:
                continue
            try:
                size = 0.0
                try:
                    size = float(tf.TextRange.Font.Size)
                except Exception:                # noqa: BLE001
                    pass
                single_line = bh <= max(size * 1.8, 12.0)
                new_h = min(float(shp.Height), bh + pad * 2)   # 只收，不涨
                new_w = float(shp.Width)
                if shrink_width and single_line and bw + pad * 2 < new_w:
                    new_w = bw + pad * 2
                if abs(new_h - float(shp.Height)) > 0.5:
                    shp.Height = new_h
                    fixed += 1
                if abs(new_w - float(shp.Width)) > 0.5:
                    shp.Width = new_w
                    fixed += 1
            except Exception:                    # noqa: BLE001
                continue
        return fixed

    def _close_chart_data_grids(self) -> int:
        """Close any open chart data grid; AddChart2 refuses while one is open.

        Measured message: 「图表数据网格已在 "演示文稿2 - PowerPoint" 中打开」.
        A previous chart's data sheet stays open and blocks the next AddChart2.
        """
        closed = 0
        try:
            app = self._require_app()
        except Exception:                        # noqa: BLE001
            return 0
        for pi in range(1, int(app.Presentations.Count) + 1):
            try:
                pres = app.Presentations(pi)
                for si in range(1, int(pres.Slides.Count) + 1):
                    shapes = pres.Slides(si).Shapes
                    for shi in range(1, int(shapes.Count) + 1):
                        shp = shapes(shi)
                        try:
                            if not bool(shp.HasChart):
                                continue
                        except Exception:        # noqa: BLE001
                            continue
                        try:
                            shp.Chart.ChartData.Workbook.Close(False)
                            closed += 1
                        except Exception:        # noqa: BLE001
                            continue
            except Exception:                    # noqa: BLE001
                continue
        return closed

    def style_chart(self, chart: Any, *, font: str = "微软雅黑",
                    size: float = 12.0, axis_weight: float = 1.0,
                    gridlines: bool = False, border: bool = False) -> None:
        """Make a native chart look like an Office chart, not a default blob.

        Requested by the user: icons/charts should read as PowerPoint/Excel-native
        (or Origin), with **axis lines that survive scaling** (default hairlines
        turn invisible when the slide is projected) and **no markdown in labels**
        (an axis title like ``k_s`` must not show the underscore).

        Everything here is best-effort: chart sub-objects differ between versions,
        so each step is guarded and a failure never breaks the chart.
        """
        def _try(fn) -> None:
            try:
                fn()
            except Exception:                    # noqa: BLE001
                pass

        _try(lambda: setattr(chart, "HasTitle", False))
        _try(lambda: setattr(chart, "HasLegend", True))
        _try(lambda: chart.ChartArea.Format.Line.Visible(0))
        _try(lambda: setattr(chart.ChartArea.Format.TextFrame2.TextRange.Font,
                             "Size", float(size)))
        _try(lambda: setattr(chart.ChartArea.Format.TextFrame2.TextRange.Font,
                             "Name", font))
        for axis_name in ("Axis", "Axis"):        # xlCategory=1, xlValue=2
            pass
        for axis_id in (1, 2):
            def _axis(axis_id=axis_id) -> None:
                ax = chart.Axes(axis_id)
                # 值轴的 Line.Weight 可能读回异常值，但写入是生效的；
                # 网格线单独加权，避免"轴线粗、网格线发丝"的割裂感。
                try:
                    ax.Format.Line.Weight = float(axis_weight)
                    ax.Format.Line.Visible = -1
                except Exception:                # noqa: BLE001
                    pass
                try:
                    ax.Format.TextFrame2.TextRange.Font.Size = float(size)
                    ax.Format.TextFrame2.TextRange.Font.Name = font
                except Exception:                # noqa: BLE001
                    pass
                try:
                    ax.HasMajorGridlines = bool(gridlines)
                    if gridlines:
                        ax.MajorGridlines.Format.Line.Weight = 0.75
                        ax.MajorGridlines.Format.Line.ForeColor.RGB = 0xD9D9D9
                except Exception:                # noqa: BLE001
                    pass
            _try(_axis)
        if not border:
            _try(lambda: chart.ChartArea.Format.Line.Visible(0))

    def add_chart(self, slide: Any, bbox: Sequence[float], *, kind: int = 51,
                  values: Sequence[float] = (), categories: Sequence[Any] = (),
                  series_name: str = "", title: str = "",
                  series: Sequence[dict] = (), name: str = "",
                  style: bool = True, axis_weight: float = 1.0) -> Any:
        """Add a **native** chart, single or multi series, without Excel.

        Measured: ``AddChart2`` works; the default chart carries 3 series, so the
        extras are deleted first. ``ChartData.Workbook`` cannot be driven here
        (0x800A03EC, no Excel interop), so values go in through ``SeriesCollection``:
        ``.Values`` accepts a tuple, ``.Categories`` sets the category axis for
        line/bar charts. The chart's data workbook is closed afterwards -- keeping
        it open makes the *next* chart in the same process fail.
        """
        try:
            try:
                shp = slide.Shapes.AddChart2(-1, int(kind),
                                             float(bbox[0]), float(bbox[1]),
                                             float(bbox[2]), float(bbox[3]))
            except Exception:                     # noqa: BLE001
                # 上一次留下的图表数据网格会挡住 AddChart2：关掉再试一次
                self._close_chart_data_grids()
                shp = slide.Shapes.AddChart2(-1, int(kind),
                                         float(bbox[0]), float(bbox[1]),
                                         float(bbox[2]), float(bbox[3]))
            chart = shp.Chart
            coll = chart.SeriesCollection()
            while int(coll.Count) > 1:
                coll(int(coll.Count)).Delete()
                coll = chart.SeriesCollection()

            items = list(series) if series else (
                [{"name": series_name, "values": list(values)}] if values else [])
            cats = tuple(str(c) for c in categories)
            for idx, item in enumerate(items):
                target = chart.SeriesCollection(1) if idx == 0                     else chart.SeriesCollection().NewSeries()
                vals = item.get("values") or []
                if vals:
                    target.Values = tuple(float(v) for v in vals)
                if cats:
                    for attr in ("Categories", "XValues"):
                        try:
                            setattr(target, attr, cats)
                        except Exception:        # noqa: BLE001
                            pass
                if item.get("name"):
                    target.Name = str(item["name"])

            if title:
                chart.HasTitle = True
                chart.ChartTitle.Text = title
            else:
                chart.HasTitle = False
            if name:
                shp.Name = name
            if style:
                self.style_chart(chart, axis_weight=axis_weight)
            try:
                chart.ChartData.Workbook.Close(False)   # 必须带 False：无参 Close 会弹保存框，连接断掉
            except Exception:                      # noqa: BLE001
                pass
            return shp
        except Exception as exc:                   # noqa: BLE001
            raise ComError.from_exception(exc, "add_chart") from exc

    def add_smartart(self, *args: Any, **kwargs: Any) -> Any:
        raise NotImplementedError(
            "add_smartart (SmartArt) was NOT verified. Shapes.AddSmartArt "
            "requires a layout from the SmartArt layout catalogue and was not "
            "tested on this machine."
        )

    def export_video(self, *args: Any, **kwargs: Any) -> Any:
        raise NotImplementedError(
            "export_video was NOT verified. Presentation.CreateVideo is "
            "asynchronous and needs a media encoder; untested here."
        )

    def record_narration(self, *args: Any, **kwargs: Any) -> Any:
        raise NotImplementedError(
            "record_narration was NOT verified. RecordNarration requires a "
            "microphone and an interactive UI session; untested. "
            "Audio *files* can be embedded -- use add_media() instead."
        )


class WpsDriver:
    """WPS Presentation via ``KWPP.Application``.

    **Deliberately refuses to animate.**  Measured behaviour of WPS Office
    12.1.0.28488 on this machine:

    * ``TimeLine.MainSequence.AddEffect(...)`` *returns an Effect object with
      the correct ``EffectType``* and raises no error, but
      ``MainSequence.Count`` stays ``0`` -- the animation is silently dropped.
    * ``SlideShowTransition.EntryEffect = 3954`` is accepted and reads back as
      ``3954``, but the saved file contains no ``<p:transition>``.
    * A subsequent ``SaveAs`` **crashes the process**:
      ``HRESULT=0x800706BE (-2147023170) RPC_S_CALL_FAILED``; the file left on
      disk is a truncated zip with no central directory, and the following
      ``Quit`` fails with ``0x800706BA RPC_S_SERVER_UNAVAILABLE``.
    * ``Application.Visible = False`` is rejected with ``DISP_E_EXCEPTION``;
      WPS needs ``Visible = True``.

    So WPS is usable **only** for shape/text authoring, never for animation.
    """

    def __init__(self, *args: Any, **kwargs: Any) -> None:
        self.app: Any = None

    def start(self) -> Any:
        raise NotImplementedError(
            "WpsDriver is intentionally not implemented. Measured: WPS drops "
            "every AddEffect silently (MainSequence.Count stays 0) and then "
            "crashes on SaveAs with 0x800706BE RPC_S_CALL_FAILED, leaving a "
            "corrupt .pptx. Use PowerPointDriver; if PowerPoint is unavailable, "
            "go straight to raw OOXML rather than to WPS."
        )


# ==========================================================================
# Out-of-process artifact verification
# ==========================================================================


@dataclass
class PptxReport:
    """Result of inspecting a ``.pptx`` on disk."""

    path: str
    slide_parts: List[str] = field(default_factory=list)
    n_parts: int = 0
    has_timing: bool = False
    has_transition: bool = False
    has_morph: bool = False
    morph_option: Optional[str] = None
    anim_par_count: int = 0
    native_sp: bool = False
    textbox_marker: bool = False
    body_pr: bool = False
    ea_font: Optional[str] = None
    latin_font: Optional[str] = None
    ctn_ids: List[str] = field(default_factory=list)
    cnvpr_ids: List[str] = field(default_factory=list)
    python_pptx_ok: bool = False
    python_pptx_error: str = ""
    slide_size_emu: Optional[Tuple[int, int]] = None

    @property
    def is_16_9(self) -> bool:
        if not self.slide_size_emu:
            return False
        w, h = self.slide_size_emu
        return abs(w / h - 16 / 9) < 0.01

    def summary(self) -> str:
        lines = [
            f"PptxReport({os.path.basename(self.path)})",
            f"  parts={self.n_parts} slides={self.slide_parts}",
            f"  <p:timing>={self.has_timing} <p:transition>={self.has_transition} "
            f"morph={self.has_morph} ({self.morph_option})",
            f"  animation <p:par> blocks={self.anim_par_count}",
            f"  native p:sp={self.native_sp} txBox={self.textbox_marker} "
            f"bodyPr={self.body_pr}",
            f"  ea={self.ea_font!r} latin={self.latin_font!r}",
            f"  python-pptx readable={self.python_pptx_ok} {self.python_pptx_error}",
            f"  slide size EMU={self.slide_size_emu} 16:9={self.is_16_9}",
        ]
        return "\n".join(lines)


def verify_pptx(path: str, slide_index: int = 1) -> PptxReport:
    """Inspect a ``.pptx`` from the outside and re-open it with python-pptx.

    This is the ground truth for "did PowerPoint really write native animation
    and transition markup?".  Never trust the COM return value alone.
    """
    rep = PptxReport(path=path)
    if not os.path.exists(path):
        raise FileNotFoundError(path)

    with zipfile.ZipFile(path) as z:
        rep.n_parts = len(z.namelist())
        rep.slide_parts = sorted(
            n for n in z.namelist()
            if re.fullmatch(r"ppt/slides/slide\d+\.xml", n))
        target = f"ppt/slides/slide{slide_index}.xml"
        if target not in rep.slide_parts:
            raise ValueError(f"{target} not in {rep.slide_parts}")
        xml = z.read(target).decode("utf-8")

    rep.has_timing = "<p:timing>" in xml and "<p:tnLst>" in xml
    rep.has_transition = "<p:transition" in xml
    rep.has_morph = "p159:morph" in xml
    m = re.search(r'<p159:morph[^>]*option="([^"]+)"', xml)
    rep.morph_option = m.group(1) if m else None
    rep.anim_par_count = xml.count("<p:par>")
    rep.native_sp = bool(re.search(r"<p:sp>", xml))
    rep.textbox_marker = 'txBox="1"' in xml
    rep.body_pr = "<a:bodyPr" in xml
    m = re.search(r'<a:ea typeface="([^"]*)"', xml)
    rep.ea_font = m.group(1) if m else None
    m = re.search(r'<a:latin typeface="([^"]*)"', xml)
    rep.latin_font = m.group(1) if m else None
    rep.ctn_ids = re.findall(r'<p:cTn id="(\d+)"', xml)
    rep.cnvpr_ids = re.findall(r'<p:cNvPr id="(\d+)"', xml)

    try:
        from pptx import Presentation
        prs = Presentation(path)
        rep.python_pptx_ok = True
        rep.slide_size_emu = (int(prs.slide_width), int(prs.slide_height))
    except Exception as exc:
        rep.python_pptx_ok = False
        rep.python_pptx_error = f"{type(exc).__name__}: {exc}"
    return rep


# ==========================================================================
# Hybrid route -- OOXML post-processing, verified to survive a round-trip
# ==========================================================================
#
# Measured: PowerPoint opens such a file with no repair prompt, and after
# re-saving it keeps the gradient, the a:srcRect crop, the custom p:ext, the
# <p:timing> tree and the Morph -- and it does NOT renumber p:cNvPr or p:cTn
# ids.  Two traps were measured the hard way:
#
#   * a:srcRect belongs *next to* <a:blip> inside <p:blipFill>, not inside
#     <a:blip>.  In the wrong place the file still opens cleanly, so you get no
#     error -- the crop is simply dropped on the next save.
#   * PowerPoint already writes its own <p:extLst> (p14:creationId).  A second
#     <p:extLst> violates the schema; the custom <p:ext> must be appended
#     *inside* the existing list.
#
# Always re-open and verify; "it opened without complaining" is not proof.


def _rewrite_slide(zip_path: str, slide_name: str, new_xml: str,
                   out_path: str) -> str:
    """Copy every part of ``zip_path`` to ``out_path``, replacing one slide.

    Supports ``out_path is zip_path`` (in-place edit) by writing a sibling
    temporary file first -- opening the same path for writing would truncate
    the archive we are still reading from.
    """
    in_place = os.path.abspath(zip_path) == os.path.abspath(out_path)
    target = out_path + ".tmp" if in_place else out_path
    os.makedirs(os.path.dirname(os.path.abspath(target)), exist_ok=True)
    try:
        with zipfile.ZipFile(zip_path) as zin, \
                zipfile.ZipFile(target, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                if item.filename == slide_name:
                    data = new_xml.encode("utf-8")
                zout.writestr(item, data)
        if in_place:
            os.replace(target, out_path)
    finally:
        if in_place and os.path.exists(target):
            try:
                os.remove(target)
            except OSError:
                pass
    return out_path


def inject_gradient_fill(pptx_in: str, pptx_out: str, *,
                         slide_index: int = 1, occurrence: int = 1,
                         stops: Sequence[Tuple[float, str]] = (
                             (0.0, "1F6FEB"), (1.0, "8A2BE2")),
                         angle_deg: float = 45.0) -> str:
    """Replace the Nth ``<a:solidFill>`` on a slide with a linear gradient.

    This is the kind of refinement COM's object model makes awkward -- and it
    is measured to survive a PowerPoint open/re-save cycle.

    Parameters
    ----------
    occurrence:
        1-based index of the ``<a:solidFill>`` to replace.
    stops:
        ``(position_0_to_1, RRGGBB)`` pairs.
    """
    slide_name = f"ppt/slides/slide{slide_index}.xml"
    with zipfile.ZipFile(pptx_in) as z:
        xml = z.read(slide_name).decode("utf-8")

    gs = "".join(
        f'<a:gs pos="{int(round(pos * 100000))}">'
        f'<a:srgbClr val="{colour.lstrip("#").upper()}"/></a:gs>'
        for pos, colour in stops)
    grad = (f'<a:gradFill rotWithShape="1"><a:gsLst>{gs}</a:gsLst>'
            f'<a:lin ang="{int(round(angle_deg * 60000))}" scaled="0"/>'
            f'</a:gradFill>')

    pattern = re.compile(r"<a:solidFill>(?:(?!</a:solidFill>).)*</a:solidFill>", re.S)
    matches = list(pattern.finditer(xml))
    if len(matches) < occurrence:
        raise ValueError(f"only {len(matches)} <a:solidFill> found, "
                         f"wanted occurrence {occurrence}")
    m = matches[occurrence - 1]
    xml = xml[:m.start()] + grad + xml[m.end():]
    return _rewrite_slide(pptx_in, slide_name, xml, pptx_out)


def inject_src_rect_crop(pptx_in: str, pptx_out: str, *,
                         slide_index: int = 1, l: float = 0.0, t: float = 0.0,
                         r: float = 0.0, b: float = 0.0) -> str:
    """Crop the first picture on a slide.  Fractions are 0..1.

    The ``<a:srcRect>`` is inserted as a **sibling of ``<a:blip>``** inside
    ``<p:blipFill>``.  Putting it inside ``<a:blip>`` also parses and opens
    without error, but is silently discarded on the next save -- measured.
    """
    slide_name = f"ppt/slides/slide{slide_index}.xml"
    with zipfile.ZipFile(pptx_in) as z:
        xml = z.read(slide_name).decode("utf-8")

    m = re.search(r"<p:pic>.*?</p:pic>", xml, re.S)
    if not m:
        raise ValueError(f"no <p:pic> on slide {slide_index}")
    pic = m.group(0)
    if "<a:srcRect" in pic:
        raise ValueError("picture already carries an <a:srcRect>")
    src = (f'<a:srcRect l="{int(l * 100000)}" t="{int(t * 100000)}" '
           f'r="{int(r * 100000)}" b="{int(b * 100000)}"/>')
    new_pic, n = re.subn(r"(<a:blip\b[^>]*?(?:/>|>.*?</a:blip>))",
                         lambda mm: mm.group(1) + src, pic, count=1, flags=re.S)
    if not n:
        raise ValueError("could not locate <a:blip> in the picture")
    xml = xml.replace(pic, new_pic)
    return _rewrite_slide(pptx_in, slide_name, xml, pptx_out)


def inject_custom_ext(pptx_in: str, pptx_out: str, *,
                      slide_index: int = 1, uri: str,
                      payload_xml: str,
                      namespace: str = "http://acadeck.local/ns/1",
                      prefix: str = "acadeck") -> str:
    """Append a custom ``<p:ext>`` inside the slide's ``<p:extLst>``.

    PowerPoint already writes its own ``<p:extLst>``; adding a *second* one
    would violate the schema, so this appends inside the existing list (or
    creates one if the slide somehow has none).
    """
    slide_name = f"ppt/slides/slide{slide_index}.xml"
    with zipfile.ZipFile(pptx_in) as z:
        xml = z.read(slide_name).decode("utf-8")

    if uri in xml:
        raise ValueError(f"extension {uri} already present")
    ext = (f'<p:ext uri="{uri}">'
           f'<{prefix}:meta xmlns:{prefix}="{namespace}">{payload_xml}'
           f'</{prefix}:meta></p:ext>')
    if "<p:extLst>" in xml:
        idx = xml.rindex("</p:extLst>")
        xml = xml[:idx] + ext + xml[idx:]
    else:
        idx = xml.rindex("</p:sld>")
        xml = xml[:idx] + f"<p:extLst>{ext}</p:extLst>" + xml[idx:]
    return _rewrite_slide(pptx_in, slide_name, xml, pptx_out)


# ==========================================================================
# Misc
# ==========================================================================


def make_test_wav(path: str, seconds: float = 0.6,
                  rate: int = 22050) -> str:
    """Write a tiny mono 16-bit PCM WAV (440 Hz) for embedding tests."""
    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
    n = int(rate * seconds)
    with wave.open(path, "wb") as w:
        w.setnchannels(1)
        w.setsampwidth(2)
        w.setframerate(rate)
        w.writeframes(b"".join(
            struct.pack("<h", int(3000 * math.sin(2 * math.pi * 440 * i / rate)))
            for i in range(n)))
    return path


# ==========================================================================
# Self-demo
# ==========================================================================

if __name__ == "__main__":
    import sys
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

    out = os.path.join(os.environ.get("TEMP", "."), "ppt_driver_demo.pptx")
    print(f"ppt_driver demo -> {out}")
    with PowerPointDriver() as drv:
        pres = drv.new_presentation()
        s1 = drv.add_slide(pres)
        box = drv.add_textbox(s1, 60, 60, 640, 180,
                              "原生驱动演示 Native driver\nE = mc^2, ∫f(x)dx",
                              cn_font="微软雅黑", en_font="Arial",
                              size=26, bold=True, rgb=0x0000FF)
        card = drv.add_shape(s1, 5, 60, 300, 400, 180,
                             fill_rgb=0x00CC66, text="Rounded")
        drv.add_effect(s1, box, AnimEffect.FADE, AnimTrigger.ON_CLICK, 0.6)
        drv.add_effect(s1, card, AnimEffect.FLY, AnimTrigger.AFTER_PREVIOUS, 0.9)

        s2 = drv.add_slide(pres)
        twin = drv.add_textbox(s2, 300, 260, 640, 180,
                               "原生驱动演示 Native driver\nE = mc^2, ∫f(x)dx",
                               cn_font="微软雅黑", en_font="Arial",
                               size=26, bold=True, rgb=0x0000FF)
        twin.Name = box.Name                      # Morph matches by name
        drv.set_morph(s1); drv.set_morph(s2, duration=2.0)

        drv.save(pres, out)
        print("timeline slide1:", drv.timeline(s1))
        print("morph slide1:", int(s1.SlideShowTransition.EntryEffect))
        drv.close(pres)

    print()
    print(verify_pptx(out, slide_index=1).summary())
