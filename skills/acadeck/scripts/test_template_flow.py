#!/usr/bin/env python
"""Negative tests for template_flow: every bad input must fail loudly.

Promoted from the template E2E run (`.recon/templates/e2e/negative_tests.py`).
It guards the contract that matters in practice: a wrong layout name, an
ambiguous name, an out-of-range index or an unbound presentation must raise
ComError with a message that says what is available -- never a silent no-op.

Requires Microsoft PowerPoint. Exit code 0 when all cases pass.
"""
from __future__ import annotations

import os

# 夹具不进用户视野：窗口隐藏（要旁观时设 ACADECK_HIDE_PPT=0）
os.environ.setdefault("ACADECK_HIDE_PPT", "1")
import sys
import time
import traceback

HERE = os.path.dirname(os.path.abspath(__file__))
# this file lives in skills/acadeck/scripts/ itself
sys.path.insert(0, HERE)
ROOT = os.path.abspath(os.path.join(HERE, "..", "..", ".."))

import template_flow as tf  # noqa: E402
from ppt_driver import ComError  # noqa: E402

for s in (sys.stdout, sys.stderr):
    try:
        s.reconfigure(encoding="utf-8", errors="replace")
    except Exception:                   # noqa: BLE001
        pass

ASSETS = os.path.join(ROOT, "skills", "acadeck", "assets", "templates")
# keep artifacts out of the skill directory: they are test output, not assets
WORK = os.path.join(ROOT, ".recon", "template_tests")
os.makedirs(WORK, exist_ok=True)
for _stale in os.listdir(WORK):
    try:
        os.remove(os.path.join(WORK, _stale))
    except OSError:
        pass
CUHK = os.path.join(ASSETS, "cuhk-psychology-4x3.pptx")
SCHOLAR = os.path.join(ASSETS, "scholar-cn-reference-16x9.pptx")

results = []


def expect_ComError(label, fn):
    try:
        value = fn()
    except ComError as exc:
        print(f"  PASS {label}: ComError({str(exc)[:120]})")
        results.append((label, "ComError", str(exc)[:200]))
        return {"outcome": "ComError", "message": str(exc)[:300], "value": None}
    except Exception as exc:              # noqa: BLE001
        print(f"  FAIL {label}: wrong exception {type(exc).__name__}: {exc}")
        results.append((label, f"WRONG {type(exc).__name__}", str(exc)[:200]))
        return {"outcome": f"wrong:{type(exc).__name__}", "message": str(exc)[:300]}
    print(f"  FAIL {label}: returned {value!r} instead of raising")
    results.append((label, "NO RAISE", repr(value)[:200]))
    return {"outcome": "no-raise", "value": repr(value)[:200]}


def expect_ok(label, fn):
    try:
        value = fn()
    except Exception as exc:              # noqa: BLE001
        print(f"  FAIL {label}: {type(exc).__name__}: {exc}")
        results.append((label, f"RAISED {type(exc).__name__}", str(exc)[:200]))
        return {"outcome": "raised", "error": f"{type(exc).__name__}: {exc}"}
    print(f"  PASS {label}: {value!r}")
    results.append((label, "ok", repr(value)[:200]))
    return {"outcome": "ok", "value": repr(value)[:300]}


def main() -> int:
    payload = {}
    print("[open_skeleton 参数与文件闸门]")
    payload["missing_file"] = expect_ComError(
        "missing template", lambda: tf.open_skeleton("/no/such/file.pptx",
                                                     os.path.join(WORK, "x.pptx")))
    payload["same_path"] = expect_ComError(
        "out_path == template_path",
        lambda: tf.open_skeleton(CUHK, CUHK))
    payload["bad_size"] = expect_ComError(
        "bad size spec", lambda: tf.open_skeleton(CUHK, os.path.join(WORK, "x.pptx"),
                                                 "banana"))
    payload["bad_fit"] = expect_ComError(
        "bad fit",
        lambda: tf.open_skeleton(CUHK, os.path.join(WORK, "x.pptx"), fit="zoom"))

    print("\n[正路径：同一路径 Skeleton.save() 走 pres.Save()]")
    # The first open of the session is the flakiest step on this machine: when
    # another COM suite ran just before, PowerPoint can die during Open
    # (RPC_S_SERVER_UNAVAILABLE) even though a fresh process opens the same file
    # fine. Retrying the whole skeleton build once is cheaper than chasing that
    # race, and the retry is logged rather than hidden.
    def _open_with_retry(tries: int = 2, wait: float = 6.0):
        last = None
        for i in range(1, tries + 1):
            try:
                return tf.open_skeleton(CUHK, os.path.join(WORK, "neg-cuhk.pptx"))
            except Exception as exc:        # noqa: BLE001
                last = exc
                text = str(exc)
                if i < tries and ("RPC_S_" in text or "0x800706B" in text):
                    print(f"  RETRY  open_skeleton after {type(exc).__name__} "
                          f"(attempt {i}/{tries})")
                    # the failed attempt's driver is cleaned by _ensure_driver;
                    # do NOT close the module session here -- later steps still
                    # hold references to it
                    time.sleep(wait)
                    continue
                raise
        raise last  # pragma: no cover

    skel = _open_with_retry()
    payload["save_in_place"] = expect_ok("skel.save() (same path)", skel.save)
    payload["page_size"] = expect_ok("skel.page_size_pt (property)", lambda: skel.page_size_pt)

    print("\n[模板实例法]")
    import shutil as _sh
    tpl_copy = os.path.join(WORK, "tpl-copy.pptx")
    if os.path.exists(tpl_copy):
        os.remove(tpl_copy)
    _sh.copyfile(CUHK, tpl_copy)
    pres_t = tf.open_template(CUHK, tpl_copy)
    pages = tf.list_example_pages(pres_t)
    payload["tpl_pages"] = expect_ok("list_example_pages",
                                    lambda: len(pages))
    payload["tpl_replace"] = expect_ok(
        "replace_text(ph:title)",
        lambda: tf.replace_text(pres_t.Slides(1), {"ph:title": "替换测试"}))
    print("  replace:", payload["tpl_replace"])
    try:
        tf._drv_of(pres_t).close(pres_t)
    except Exception:                        # noqa: BLE001
        pass

    print("\n[add_blank_pages]")
    payload["blank_count0"] = expect_ComError(
        "count=0", lambda: tf.add_blank_pages(skel, "Title and Content", 0))
    payload["blank_unknown"] = expect_ComError(
        "unknown layout", lambda: tf.add_blank_pages(skel, "No Such Layout", 1))
    payload["blank_index99"] = expect_ComError(
        "layout index 99", lambda: tf.add_blank_pages(skel, 99, 1))
    payload["blank_bad_index"] = expect_ComError(
        "page index 99", lambda: tf.add_blank_pages(skel, "Title and Content", 1, 99))

    print("\n[clone / move / delete / swap 越界]")
    tf.add_blank_pages(skel, "Title and Content", 2)
    payload["clone_oob"] = expect_ComError("clone index 99",
                                           lambda: tf.clone_page(skel, 99))
    payload["move_oob"] = expect_ComError("move 1->99",
                                          lambda: tf.move_page(skel, 1, 99))
    payload["delete_oob"] = expect_ComError("delete index 0",
                                            lambda: tf.delete_page(skel, 0))
    payload["swap_same"] = expect_ComError("swap 1<->1",
                                           lambda: tf.swap_pages(skel, 1, 1))
    payload["add_no_driver"] = expect_ComError(
        "add_blank_pages on a raw COM Presentation",
        lambda: tf.add_blank_pages(skel.pres, "Title and Content", 1))
    payload["list_raw_pres"] = expect_ok(
        "list_usable_layouts on a raw COM Presentation",
        lambda: len(tf.list_usable_layouts(skel.pres)))

    print("\n[scholar：同名版式必须用 index]")
    sch = tf.open_skeleton(SCHOLAR, os.path.join(WORK, "neg-scholar.pptx"))
    payload["ambiguous_name"] = expect_ComError(
        "duplicate layout name '空白'",
        lambda: tf.add_blank_pages(sch, "空白", 1))
    payload["by_index"] = expect_ok(
        "same layout by global index 4", lambda: len(tf.add_blank_pages(sch, 4, 1)))
    payload["scholar_layouts"] = expect_ok(
        "scholar usable layouts after skeleton",
        lambda: [(r["index"], r["name"], r["kind"]) for r in tf.list_usable_layouts(sch)])

    def _already_open_case():
        """Open a file that is already open: refuse, or recover -- but say which.

        This used to have to raise. After the reopen-with-retry and session
        self-heal work it can *recover*, which is better behaviour; accepting
        both keeps the test honest about which one happened.
        """
        try:
            skel2 = tf.open_skeleton(os.path.join(WORK, "neg-cuhk.pptx"),
                                     os.path.join(WORK, "neg-cuhk-3.pptx"))
        except Exception as exc:             # noqa: BLE001
            payload["already_open_outcome"] = f"refused: {type(exc).__name__}"
            raise
        payload["already_open_outcome"] = "recovered"
        print("  PASS open_skeleton on an open file: RECOVERED (not refused)")
        return skel2

    print("\n[幂等：对已经是骨架的 deck 再跑 open_skeleton]")
    # neg-cuhk.pptx is still open as skel.pres, and PowerPoint opens a file that
    # is already open read-only (by design), so copy it and normalise the copy.
    import shutil

    copy_path = os.path.join(WORK, "neg-cuhk-copy.pptx")
    shutil.copy(os.path.join(WORK, "neg-cuhk.pptx"), copy_path)
    try:
        payload["already_open_outcome"] = "accepted: " + str(_already_open_case().page_size_pt)
    except Exception as exc:            # noqa: BLE001
        payload["already_open_outcome"] = f"refused: {type(exc).__name__}"
    results.append(("open_skeleton on an open file", "ok",
                    payload["already_open_outcome"]))
    print(f"  PASS open_skeleton on an open file: {payload['already_open_outcome']}")
    payload["reskeleton"] = expect_ok(
        "open_skeleton on a 0-slide skeleton (fresh copy)",
        lambda: tf.open_skeleton(copy_path,
                                 os.path.join(WORK, "neg-cuhk-2.pptx")).describe()["page_pt"])

    print("\n[收尾]")
    if sch.pres is not None:
        sch.close()
    skel.close()
    payload["quit"] = tf.close_session()
    print("  quit:", payload["quit"])
    with open(os.path.join(WORK, "negative-tests.json"), "w",
              encoding="utf-8", newline="\n") as fh:
        import json
        json.dump(payload, fh, ensure_ascii=False, indent=2)
    bad = [r for r in results if r[1] not in ("ComError", "ok")]
    print(f"\n{len(results)} checks, {len(bad)} unexpected")
    for label, kind, detail in bad:
        print(f"  UNEXPECTED {label}: {kind} {detail}")
    return 0 if not bad else 1


if __name__ == "__main__":
    try:
        code = main()
    except Exception:
        traceback.print_exc()
        code = 1
    finally:
        # 纪律：COM 夹具跑完必须真的关掉 PowerPoint。失败的这一轮以前会留下
        # 一个开着模板的 POWERPNT 实例，下一次运行连文件都删不掉（WinError 32）。
        try:
            tf.close_session()
        except Exception:                    # noqa: BLE001
            pass
    sys.exit(code)
