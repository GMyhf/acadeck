#!/usr/bin/env python
"""Check slide copy against the writing rules (自然语言写作规则).

Slides are read aloud and read at a glance, so the failure modes are copy-level,
not layout-level:

* 防御句（"需要说明的是……"）——删掉读者不会误解，留着只是作者自保；
* 对举（"前者……后者……"、"不是……而是……"）——观众要自己拼两半；
* 假转折（"还得、还要"）——读起来像没说完；
* 口号/格言收尾（"路还很长"）——没有信息量。

The rules come from `自然语言写作规则.md` (user-supplied). This script only
flags what can be judged from the text itself; anything needing context is a
`tip`, never a `warn`.

    python check_copy.py --deck output/x.pptx
    python check_copy.py --plan work/x/plan.json
    python check_copy.py --deck x.pptx --json out.json

Exit codes: 0 clean, 1 problems found, 2 cannot read.
"""
from __future__ import annotations

import argparse
import json
import re
import sys
import zipfile
from pathlib import Path

A = "http://schemas.openxmlformats.org/drawingml/2006/main"

# (pattern, rule, severity, what to do).  Ordered: first match wins per sentence.
PATTERNS: list[tuple[str, str, str, str]] = [
    # 规则 22⑥：禁用词（判断不了语境，所以只标 warn，句式近似的给 tip）
    (r"是为了|就是为了|是要让|就在于|难就难在|之所以.{0,12}是因为", "R22⑥ 禁用结构",
     "warn", "改成「因为……所以……」或直接写因果顺序"),
    (r"在于|难在|要看|还要看|取决于|看的是|算的是|受.{0,6}左右|关键看|主要看", "R22⑥ 禁用词",
     "tip", "直接写「因素怎样、结论就怎样」"),
    (r"是两回事|是完全不同的", "R22⑥ 禁用词", "warn", "写清区别本身，不用「两回事」交代"),
    # 规则 22① ③ ⑤
    (r"不是.{1,16}而是|并非.{1,16}而是|与其说.{1,16}不如说", "R22① 否定对举",
     "warn", "用一个主干直接写结论"),
    (r"不能说明|不意味着|不代表|不等于|不能证明|不表示|并不说明|说明不了|推不出|不足以证明",
     "R22③ 先扬后否", "warn", "改写成「这件事说明了什么」"),
    (r"前者|后者|其一|其二|一方面|另一方面|一条是|另一条是|前一种|后一种|前一项|后一项",
     "R22⑤ 对举指代", "warn", "只写要紧的一方，另一方降成条件"),
    (r"反过来", "R22⑤ 对举指代", "tip", "句首的「反过来」是在造对照，改成一个主干"),
    # 规则 21 防御句
    (r"需要说明的是|需要注意的是|应当指出|需要指出|具体还需结合实际情况|本节仅讨论",
     "R21 防御句", "warn", "整句删除；读者看不出会误解什么，就是自保"),
    (r"别把.{0,20}当成|别把.{0,20}算|当然.{0,8}也可以|无须等到|不必等到",
     "R21 防御句", "warn", "整句删除"),
    # 规则 1 假转折
    (r"还得|还需|还须|仍需|仍需要|依然需要|照样要|仍然需要", "R1 假转折",
     "warn", "把下一步直接写出，或写成前一步的条件"),
    # 规则 15 结尾口号
    (r"路还很长|只是开了个头|这才刚刚开始|任重道远", "R15 口号收尾",
     "warn", "讲完最后一个论点就停"),
    # 规则 7 主谓之间塞逗号（近似：逗号后紧跟"是"且逗号前不是长状语）
    (r"[^，。]{2,8}，是[^，。]{2,}", "R7 主谓被切开", "tip",
     "删掉逗号，或把前半改成一个完整小句"),
]


def sentences(text: str) -> list[str]:
    parts = re.split(r"[。！？；\n]+", text)
    return [p.strip() for p in parts if p.strip()]


def deck_text(path: Path) -> dict[int, list[str]]:
    """{slide_index: [paragraph, ...]} for a pptx (tables included).

    必须按段落取。把整页所有文本框拼成一句，会产生"跨两个无关元素的假长句"，
    实测能刷出 12 条全部误报的「长句」。
    """
    from lxml import etree

    out: dict[int, list[str]] = {}
    with zipfile.ZipFile(path) as zf:
        names = [n for n in zf.namelist()
                 if re.fullmatch(r"ppt/slides/slide\d+\.xml", n)]
        names.sort(key=lambda n: int(re.search(r"(\d+)", Path(n).stem).group(1)))  # type: ignore[union-attr]
        for i, name in enumerate(names, start=1):
            root = etree.fromstring(zf.read(name))
            paras: list[str] = []
            for para in root.iter(f"{{{A}}}p"):
                txt = "".join((t.text or "") for t in para.iter(f"{{{A}}}t")).strip()
                if txt:
                    paras.append(txt)
            out[i] = paras
    return out


def plan_text(path: Path) -> dict[int, list[str]]:
    data = json.loads(path.read_text(encoding="utf-8"))
    pages = data.get("logical_pages") or data.get("slides") or []

    def walk(obj) -> list[str]:
        if isinstance(obj, str):
            return [obj]
        if isinstance(obj, dict):
            return [s for v in obj.values() for s in walk(v)]
        if isinstance(obj, list):
            return [s for v in obj for s in walk(v)]
        return []

    out: dict[int, list[str]] = {}
    for i, page in enumerate(pages, start=1):
        out[i] = [x for x in walk(page) if x.strip()]
    return out


# 标题句式：用户明确否掉"叙事句标题"（"三个判据把『不规则』变成可判定"）。
# 要的是**概括性陈述/概念短语**，透过现象看本质。
TITLE_NARRATIVE = [
    ("把…变成/使…成为", re.compile(r"[把将让使].{0,12}(变成|成为|化作|转化)")),
    ("带你/一文/看懂/了解", re.compile(r"带你|一文|看懂|读懂|走近")),
    ("疑问句", re.compile(r"[？?]$")),
    ("感叹/口号", re.compile(r"[！!]$|加油|必胜")),
    ("引号花活", re.compile(r"[「『]")),
    ("我们/大家", re.compile(r"^(我们|大家|咱们)")),
    ("如何/为什么开头", re.compile(r"^(如何|怎样|为什么|怎么)")),
]

CONCEPT_NOUNS = ("判据", "机制", "模型", "规律", "结构", "条件", "边界", "趋势", "预算",
                 "量纲", "极限", "分布", "关系", "特征", "来源", "假设", "近似", "修正",
                 "误差", "标定", "阈值", "区间", "分类", "对照", "演化", "路径", "框架",
                 "定义", "约束", "近似式", "信号", "判据式")


def check_title(text: str) -> list[tuple[str, str]]:
    """Return [(rule, why)] when a title reads like a slogan instead of a concept."""
    out: list[tuple[str, str]] = []
    for why, pattern in TITLE_NARRATIVE:
        if pattern.search(text):
            out.append(("title-narrative", f"标题是叙事/口号式（{why}）"))
            break
    if not out and not any(n in text for n in CONCEPT_NOUNS) and len(text) > 16:
        out.append(("title-not-concept",
                    "标题没有概括性概念词（判据/机制/模型/规律…），读起来像半句话"))
    return out


def check(pages: dict[int, list[str]], *, min_len: int = 6) -> list[dict]:
    findings: list[dict] = []
    for page_no, paras in pages.items():
        # 标题句式：第 1 页是封面，不判标题（封面常带题号/日期行）；
        # 其余页取**最长的一段**当标题（第一段常常是页眉或题注）。
        title = ""
        if page_no > 1 and paras:
            title = max(paras, key=len)
        if title:
            for rule, why in check_title(str(title)[:40]):
                findings.append({
                    "page": page_no, "rule": rule, "severity": "warn",
                    "text": str(title)[:40],
                    "fix": "标题改成概括性陈述/概念短语（判据、机制、模型、规律…），"
                           "不要叙事句、口号或引号花活",
                })
        for para in paras:
          for sent in sentences(para):
            if len(sent) < min_len:
                continue
            for pattern, rule, severity, advice in PATTERNS:
                if re.search(pattern, sent):
                    findings.append({
                        "page": page_no, "rule": rule, "severity": severity,
                        "text": sent[:60], "fix": advice,
                    })
                    break
        # slide-specific: a claim longer than one breath
        for para in paras:
          for sent in sentences(para):
            if len(sent) > 60:
                findings.append({
                    "page": page_no, "rule": "长句", "severity": "tip",
                    "text": sent[:60], "fix": "拆成两句；幻灯片上一句不超过一行半",
                })
                break
    return findings


def main(argv: list[str] | None = None) -> int:
    for stream in (sys.stdout, sys.stderr):
        enc = (getattr(stream, "encoding", "") or "").lower().replace("-", "")
        if enc != "utf8":
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")  # type: ignore[union-attr]
            except (AttributeError, ValueError):
                pass

    ap = argparse.ArgumentParser(description="Check slide copy against the writing rules.")
    src = ap.add_mutually_exclusive_group(required=True)
    src.add_argument("--deck")
    src.add_argument("--plan")
    ap.add_argument("--json")
    ap.add_argument("--strict", action="store_true", help="tips fail too")
    ap.add_argument("--selftest", action="store_true",
                    help="pass when the checker *does* find warnings (fixture mode)")
    ap.add_argument("--quiet", action="store_true")
    args = ap.parse_args(argv)

    try:
        if args.deck:
            path = Path(args.deck)
            if not path.is_file():
                raise FileNotFoundError(path)
            pages = deck_text(path)
            label = path.name
        else:
            path = Path(args.plan)
            if not path.is_file():
                raise FileNotFoundError(path)
            pages = plan_text(path)
            label = path.name
    except (FileNotFoundError, zipfile.BadZipFile, json.JSONDecodeError) as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 2

    findings = check(pages)
    warns = [f for f in findings if f["severity"] == "warn"]
    tips = [f for f in findings if f["severity"] == "tip"]

    if not args.quiet:
        print(f"\n文字检查 · {label}（{len(pages)} 页，{len(findings)} 条）")
        for f in findings:
            mark = "WARN" if f["severity"] == "warn" else "tip "
            print(f"  [{mark}] p{f['page']:<2} {f['rule']:<14} {f['text']}")
            print(f"           -> {f['fix']}")
    # 汇总行始终打印：selfcheck 靠它取数（--quiet 只静音明细）
    print(f"{len(warns)} warn, {len(tips)} tip")

    if args.json:
        Path(args.json).write_text(json.dumps(
            {"file": label, "findings": findings,
             "warn": len(warns), "tip": len(tips)}, ensure_ascii=False, indent=2),
            encoding="utf-8")

    if args.selftest:
        # 回归测试用：样本故意违规，检查器必须报出来才算通过
        return 0 if warns else 1
    bad = warns or (args.strict and tips)
    return 1 if bad else 0


if __name__ == "__main__":
    raise SystemExit(main())
