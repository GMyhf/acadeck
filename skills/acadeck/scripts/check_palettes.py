#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""check_palettes.py -- validate skills/acadeck/data/palettes.json.

Run:  python check_palettes.py            (default file: ../data/palettes.json)
      python check_palettes.py <path>

Checks per palette
  1. schema      : id / name_zh / use_case / roles / dark_variant / gradients / contrast
  2. hex         : every colour is #RRGGBB (6 hex digits, case-insensitive)
  3. roles       : all 8 semantic roles present in roles *and* dark_variant
  4. contrast    : WCAG 2.x ratio, recomputed here from the hex values
                     ink   vs paper      >= 4.50  (body text)
                     muted vs paper      >= 4.50  (secondary text is still body text)
                     accent vs paper     >= 4.50  (accent is also used for runs of text)
                     data_* vs paper     >= 3.00  (WCAG 1.4.11 non-text contrast)
                   same thresholds for the dark variant against dark paper.
  5. declared    : the contrast numbers stored in the JSON must match the
                   recomputed ones (tolerance 0.05), so a hand-edited file
                   cannot claim a ratio it does not have.
  6. gradients   : stops strictly increasing, all inside [0,1], first <= 0.15,
                   last >= 0.85; "mild" gradient rule:
                     dL = |relative luminance difference|      <= 0.15
                     dH = hue delta when both ends have chroma >= 0.06  <= 25 deg
                     chroma = (max-min)/255; for kind != "detail" (large areas)
                              max chroma <= 0.45
                   This is what rejects the violet -> blue "AI" ramp
                   (dH ~ 45 deg) and any strong colour diagonal.

Exit code 0 = every palette passed, 1 = at least one failure, 2 = file/schema error.
"""

from __future__ import annotations

import colorsys
import json
import os
import sys

REQUIRED_ROLES = (
    "paper", "ink", "muted", "accent",
    "data_theory", "data_exp", "data_error", "warn",
)

THRESHOLDS = {
    "body_bg": 4.50,
    "title_bg": 3.00,
    "muted_bg": 4.50,
    "accent_bg": 4.50,
    "data_min_bg": 3.00,
    "dark_body_bg": 4.50,
    "dark_title_bg": 3.00,
    "dark_muted_bg": 4.50,
    "dark_accent_bg": 4.50,
    "dark_data_min_bg": 3.00,
}

DECLARED_TOLERANCE = 0.05
MAX_DL = 0.15
MAX_DH = 25.0
MIN_CHROMA_FOR_HUE = 0.06
MAX_CHROMA_LARGE_AREA = 0.45


# --------------------------------------------------------------------------- colour

def parse_hex(value):
    """Return (r, g, b) 0-255, or None when the string is not #RRGGBB."""
    if not isinstance(value, str):
        return None
    s = value.strip()
    if len(s) != 7 or not s.startswith("#"):
        return None
    try:
        return tuple(int(s[i:i + 2], 16) for i in (1, 3, 5))
    except ValueError:
        return None


def _channel_luminance(c):
    c = c / 255.0
    return c / 12.92 if c <= 0.04045 else ((c + 0.055) / 1.055) ** 2.4


def relative_luminance(rgb):
    r, g, b = rgb
    return (0.2126 * _channel_luminance(r)
            + 0.7152 * _channel_luminance(g)
            + 0.0722 * _channel_luminance(b))


def contrast_ratio(rgb_a, rgb_b):
    la, lb = relative_luminance(rgb_a), relative_luminance(rgb_b)
    hi, lo = max(la, lb), min(la, lb)
    return (hi + 0.05) / (lo + 0.05)


def chroma(rgb):
    return (max(rgb) - min(rgb)) / 255.0


def hue_degrees(rgb):
    r, g, b = (c / 255.0 for c in rgb)
    return colorsys.rgb_to_hsv(r, g, b)[0] * 360.0


def hue_delta(rgb_a, rgb_b):
    d = abs(hue_degrees(rgb_a) - hue_degrees(rgb_b))
    return min(d, 360.0 - d)


# --------------------------------------------------------------------------- checks

class PaletteReport:
    def __init__(self, pid):
        self.id = pid
        self.failures = []
        self.notes = []

    def fail(self, msg):
        self.failures.append(msg)

    @property
    def ok(self):
        return not self.failures


def check_roles(rep, block_name, block):
    if not isinstance(block, dict):
        rep.fail("%s: 不是对象" % block_name)
        return {}
    out = {}
    for role in REQUIRED_ROLES:
        if role not in block:
            rep.fail("%s: 缺少角色 %s" % (block_name, role))
            continue
        rgb = parse_hex(block[role])
        if rgb is None:
            rep.fail("%s.%s: 非法 hex %r（要求 #RRGGBB）" % (block_name, role, block[role]))
            continue
        out[role] = rgb
    extra = set(block) - set(REQUIRED_ROLES)
    if extra:
        rep.notes.append("%s 含额外角色 %s（忽略）" % (block_name, ", ".join(sorted(extra))))
    return out


def check_gradients(rep, grads):
    if not isinstance(grads, list) or not grads:
        rep.fail("gradients: 必须是非空数组")
        return
    for i, g in enumerate(grads):
        tag = "gradients[%d]%s" % (i, " (%s)" % g.get("name") if isinstance(g, dict) and g.get("name") else "")
        if not isinstance(g, dict):
            rep.fail("%s: 不是对象" % tag)
            continue
        a, b = parse_hex(g.get("from")), parse_hex(g.get("to"))
        if a is None:
            rep.fail("%s: from 非法 hex %r" % (tag, g.get("from")))
        if b is None:
            rep.fail("%s: to 非法 hex %r" % (tag, g.get("to")))
        angle = g.get("angle")
        if not isinstance(angle, (int, float)) or isinstance(angle, bool):
            rep.fail("%s: angle 必须是数字，得到 %r" % (tag, angle))
        elif not (-360 <= angle <= 360):
            rep.fail("%s: angle 超出 -360..360" % tag)
        stops = g.get("stops")
        if not isinstance(stops, list) or not stops:
            rep.fail("%s: stops 必须是非空数组" % tag)
            continue
        if any((not isinstance(s, (int, float))) or isinstance(s, bool) for s in stops):
            rep.fail("%s: stops 只能含数字，得到 %r" % (tag, stops))
            continue
        bad = [(stops[j], stops[j + 1]) for j in range(len(stops) - 1) if not stops[j] < stops[j + 1]]
        if bad:
            rep.fail("%s: stops 必须严格递增，违规 %s" % (tag, bad))
        if any(s < 0.0 or s > 1.0 for s in stops):
            rep.fail("%s: stops 必须落在 [0,1]，得到 %s" % (tag, stops))
        else:
            if stops[0] > 0.15:
                rep.fail("%s: stops[0]=%.3f > 0.15（渐变未覆盖起点）" % (tag, stops[0]))
            if stops[-1] < 0.85:
                rep.fail("%s: stops[-1]=%.3f < 0.85（渐变未覆盖终点）" % (tag, stops[-1]))
        if a is None or b is None:
            continue
        dl = abs(relative_luminance(a) - relative_luminance(b))
        if dl > MAX_DL:
            rep.fail("%s: 明度差 dL=%.3f > %.2f，属于强渐变而非“略渐变”" % (tag, dl, MAX_DL))
        ca, cb = chroma(a), chroma(b)
        if ca >= MIN_CHROMA_FOR_HUE and cb >= MIN_CHROMA_FOR_HUE:
            dh = hue_delta(a, b)
            if dh > MAX_DH:
                rep.fail("%s: 色相差 dH=%.1f° > %.0f°（典型 AI 味紫蓝斜切）" % (tag, dh, MAX_DH))
        if g.get("kind") != "detail" and max(ca, cb) > MAX_CHROMA_LARGE_AREA:
            rep.fail("%s: 大面积渐变端色 chroma=%.2f > %.2f，饱和色块禁止用于底/封面"
                     % (tag, max(ca, cb), MAX_CHROMA_LARGE_AREA))


def check_contrast(rep, light, dark, declared):
    computed = {
        "body_bg": contrast_ratio(light["ink"], light["paper"]),
        "title_bg": contrast_ratio(light["ink"], light["paper"]),
        "muted_bg": contrast_ratio(light["muted"], light["paper"]),
        "accent_bg": contrast_ratio(light["accent"], light["paper"]),
        "data_min_bg": min(contrast_ratio(light[k], light["paper"])
                           for k in ("data_theory", "data_exp", "data_error")),
        "dark_body_bg": contrast_ratio(dark["ink"], dark["paper"]),
        "dark_title_bg": contrast_ratio(dark["ink"], dark["paper"]),
        "dark_muted_bg": contrast_ratio(dark["muted"], dark["paper"]),
        "dark_accent_bg": contrast_ratio(dark["accent"], dark["paper"]),
        "dark_data_min_bg": min(contrast_ratio(dark[k], dark["paper"])
                                for k in ("data_theory", "data_exp", "data_error")),
    }
    for key, need in THRESHOLDS.items():
        got = computed[key]
        if got + 1e-9 < need:
            rep.fail("contrast.%s 实测 %.2f:1 < 要求 %.2f:1" % (key, got, need))
    if not isinstance(declared, dict):
        rep.fail("contrast: 缺失或不是对象")
        return computed
    for key, got in computed.items():
        if key not in declared:
            rep.fail("contrast.%s 未在 JSON 中声明实测值" % key)
            continue
        value = declared[key]
        if not isinstance(value, (int, float)) or isinstance(value, bool):
            rep.fail("contrast.%s 必须是数字，得到 %r" % (key, value))
            continue
        if abs(value - got) > DECLARED_TOLERANCE:
            rep.fail("contrast.%s 声明 %.2f 与重算 %.2f 不符（容差 %.2f）"
                     % (key, value, got, DECLARED_TOLERANCE))
    return computed


def check_palette(idx, p):
    pid = p.get("id") if isinstance(p, dict) else None
    rep = PaletteReport(pid if isinstance(pid, str) and pid else "#%d" % idx)
    if not isinstance(p, dict):
        rep.fail("顶层元素不是对象")
        return rep, {}
    for key in ("id", "name_zh", "use_case", "roles", "dark_variant", "gradients", "contrast"):
        if key not in p:
            rep.fail("缺少字段 %s" % key)
    for key in ("id", "name_zh", "use_case"):
        if key in p and (not isinstance(p[key], str) or not p[key].strip()):
            rep.fail("%s 必须是非空字符串" % key)
    light = check_roles(rep, "roles", p.get("roles"))
    dark = check_roles(rep, "dark_variant", p.get("dark_variant"))
    check_gradients(rep, p.get("gradients"))
    if len(light) == len(REQUIRED_ROLES) and len(dark) == len(REQUIRED_ROLES):
        computed = check_contrast(rep, light, dark, p.get("contrast"))
    else:
        rep.fail("角色不齐，跳过对比度计算")
        computed = {}
    return rep, computed


def main(argv):
    here = os.path.dirname(os.path.abspath(__file__))
    default = os.path.join(os.path.dirname(here), "data", "palettes.json")
    path = argv[1] if len(argv) > 1 else default
    if not os.path.isfile(path):
        print("找不到文件: %s" % path)
        return 2
    try:
        with open(path, encoding="utf-8") as fh:
            data = json.load(fh)
    except Exception as exc:  # noqa: BLE001
        print("JSON 解析失败: %s" % exc)
        return 2
    if not isinstance(data, list):
        print("顶层必须是数组")
        return 2

    print("校验文件: %s" % path)
    print("调色板数量: %d" % len(data))
    print("-" * 72)

    passed = failed = 0
    for i, p in enumerate(data):
        rep, computed = check_palette(i, p)
        head = "%-20s %s" % (rep.id, "PASS" if rep.ok else "FAIL")
        if computed:
            head += ("   body=%.2f:1  title=%.2f:1  muted=%.2f:1  accent=%.2f:1  data>=%.2f:1"
                     % (computed["body_bg"], computed["title_bg"], computed["muted_bg"],
                        computed["accent_bg"], computed["data_min_bg"]))
        print(head)
        if computed:
            print(" " * 21 + "dark variant: body=%.2f:1  muted=%.2f:1  accent=%.2f:1  data>=%.2f:1"
                  % (computed["dark_body_bg"], computed["dark_muted_bg"],
                     computed["dark_accent_bg"], computed["dark_data_min_bg"]))
        for n in rep.notes:
            print(" " * 21 + "note: %s" % n)
        for f in rep.failures:
            print(" " * 21 + "x  %s" % f)
        if rep.ok:
            passed += 1
        else:
            failed += 1

    print("-" * 72)
    print("通过 %d / 失败 %d / 共 %d" % (passed, failed, len(data)))
    if failed:
        print("结论: 不通过")
        return 1
    print("结论: 全部通过（hex 合法、角色齐全、对比度达标且与声明一致、渐变 stop 递增且温和）")
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
