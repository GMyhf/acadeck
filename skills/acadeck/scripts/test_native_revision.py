"""Regression checks using only scratch PowerPoints and real Microsoft PowerPoint."""
from argparse import Namespace
from contextlib import redirect_stderr, redirect_stdout
from copy import deepcopy
import hashlib
from io import StringIO
import json
import os
from pathlib import Path
import tempfile
import subprocess
import sys
import unittest
import wave

from PIL import Image

from native_revision import native_apply, notes_range, verify
from ops import equation
from ppt_driver import AnimEffect, AnimTrigger, EntryEffect, PowerPointDriver
from revision_history import RevisionHistory
from revision_plan import capture, merge, planned_order, write
from revision_snapshot import KEY, lookup_shape, scan


class NativeRevisionTest(unittest.TestCase):
    def test_revision_and_parallel_merge(self):
        os.environ["ACADECK_SINGLE_WINDOW"] = "0"
        os.environ["ACADECK_HIDE_PPT"] = "1"
        with tempfile.TemporaryDirectory(prefix="acadeck-revision-test-", ignore_cleanup_errors=True) as d:
            out = Path(d)
            deck_path = out / "baseline.pptx"
            branch_path = out / "branch.pptx"
            photo1 = out / "image1.png"
            photo2 = out / "image2.png"
            Image.new("RGB", (40, 25), "#173C6B").save(photo1)
            Image.new("RGB", (40, 25), "#B25332").save(photo2)
            wav = out / "voice.wav"
            with wave.open(str(wav), "w") as stream:
                stream.setparams((1, 1, 8000, 0, "NONE", ""))
                stream.writeframes(bytes([128]) * 160)
            with PowerPointDriver() as drv:
                deck = drv.new_presentation(13.333, 7.5)
                slides = [drv.add_slide(deck) for _ in range(4)]
                ids = [int(slide.SlideID) for slide in slides]
                for i, slide in enumerate(slides, 1):
                    title = drv.add_textbox(slide, 60, 55, 460, 50,
                                            text=f"本页 {i}", name="native-title", size=30)
                    if i in (2, 3):
                        drv.add_textbox(slide, 851, 500, 45, 19, text="02",
                                        name="original-pagenum-fine", size=12)
                    elif i == 4:
                        drv.add_textbox(slide, 851, 500, 45, 19, text="03",
                                        name="original-pagenum-fine", size=12)
                title = slides[1].Shapes("native-title")
                title.TextFrame.TextRange.Characters(1, 2).Font.Bold = -1
                drv.add_effect(slides[1], title, AnimEffect.FADE, AnimTrigger.ON_CLICK, .3)
                a = drv.add_picture(slides[1], str(photo1), 100, 100, 210, 135)
                a.Name = "figure"
                drv.add_textbox(slides[1], 500, 60, 20, 23, text="B", name="neighbor")
                drv.add_media(slides[2], str(wav), 30, 130, 15, 15)
                equation(drv, slides[2], "native-equation", (160, 188, 340, 68), r"I_C = mr^2/2")
                drv.set_transition(slides[2], EntryEffect.FADE, .45)
                notes_range(slides[1]).Text = "汇报人甲 · 15 秒\r先看这张"
                drv.save(deck, str(deck_path))
                deck.SaveCopyAs(str(branch_path), 24)
                drv.close(deck)
                branch = drv.open(str(branch_path), with_window=False)
                foreign = drv.add_slide(branch, index=4)
                drv.add_textbox(foreign, 64, 52, 600, 48, text="分支添加的原生页",
                                name="branch-title", size=26)
                drv.set_transition(foreign, EntryEffect.FADE, .3)
                img = drv.add_picture(foreign, str(photo1), 100, 140, 210, 125)
                img.Name = "branch-photo"
                drv.add_effect(foreign, img, AnimEffect.FADE, AnimTrigger.ON_CLICK, .3)
                notes_range(foreign).Text = "汇报人乙 · 8 秒\r并行追加的讲稿"
                branch.Slides.FindBySlideID(ids[1]).Shapes("native-title").TextFrame.TextRange.Characters(4, 1).Text = "甲"
                drv.save(branch, str(branch_path))
                drv.close(branch)

            baseline = scan(deck_path)
            self.assertGreater(sum(sh.formulas for sh in baseline[2].shapes), 0, "Word 原生公式未进测试稿")
            branch_patch = capture(deck_path, branch_path, "lab-a", out / "assets")
            self.assertEqual(len(branch_patch["changes"]), 1)
            self.assertEqual(len(branch_patch["insertions"]), 1)
            self.assertEqual(planned_order(baseline, [
                {"key": "A", "after": ids[1]}, {"key": "B", "after": ids[1]},
                {"key": "A-STEP", "after": "@A"}
            ]), [*ids[:2], "A", "A-STEP", "B", *ids[2:]])
            source_shape = lookup_shape(baseline[1], "figure")
            self.assertTrue(source_shape.can_replace_picture, f"unexpected imported picture: {source_shape}")
            other = {"changes": [
                {"slide": ids[1], "shape": "native-title", "field": "top", "before": 55, "after": 64},
                {"slide": ids[1], "shape": "figure", "field": "picture", "before": source_shape.picture,
                 "after": {"file": str(photo2)}},
                {"slide": ids[2], "field": "notes", "before": "", "after": "汇报人乙 · 9 秒\n动画补充"},
            ], "insertions": [{"key":"divider-1","after":0,"role":"DIVIDER","title":"实验结果"}]}
            conflict = deepcopy(branch_patch)
            conflict["changes"][0]["after"] = "另一种标题"
            with self.assertRaisesRegex(ValueError, "冲突"):
                merge(baseline, [("甲", branch_patch), ("乙", conflict)])
            mixed = merge(baseline, [("甲", branch_patch), ("乙", other)])
            self.assertEqual(len(mixed["changes"]), 4)
            inputs = out / "merged.json"
            write(inputs, mixed)
            opts = Namespace(sync=True, command="apply", outline=out/"outline.md",
                             script=out/"talk.md", numbering="shared", start=1, preview=out/"preview")
            original = deck_path.read_bytes()
            with self.assertRaisesRegex(ValueError, "冲突"):
                native_apply(deck_path, [("甲", branch_patch), ("乙", conflict)], opts)
            self.assertEqual(deck_path.read_bytes(), original)
            self.assertEqual(native_apply(deck_path, [("merged", mixed)], opts), 0)
            done = scan(deck_path, check_package=True)
            self.assertEqual(len(done), 6)
            self.assertEqual([s.id for s in done if s.id in ids], ids)
            current = next(s for s in done if s.id == ids[1])
            self.assertEqual(current.title, "本页 甲")
            self.assertEqual(lookup_shape(current, "native-title").bbox[1], 64)
            self.assertEqual(lookup_shape(current, "figure").picture,
                             hashlib.sha256(photo2.read_bytes()).hexdigest())
            self.assertEqual([s.footers[0].text if s.footers else "" for s in done],
                             ["", "", "02", "02", "03", "04"])
            self.assertTrue(Path(opts.preview / f"{current.id}.png").is_file())
            self.assertIn("并行追加的讲稿", opts.script.read_text(encoding="utf8"))
            self.assertIn("本页 甲", opts.outline.read_text(encoding="utf8"))
            self.assertIn("32 秒", opts.script.read_text(encoding="utf8"))
            self.assertEqual(len([s for s in done if KEY in s.tags]), 2)
            self.assertEqual(len(merge(done, [("重试", mixed)])["changes"]), 4)
            opts.preview = None
            self.assertEqual(native_apply(deck_path, [("重试", mixed)], opts), 0)
            self.assertEqual([s.id for s in scan(deck_path)], [s.id for s in done])
            broken = deepcopy(done)
            preserved = next(s for s in broken if s.id == ids[2])
            lost = next(sh for sh in preserved.shapes if sh.formulas)
            preserved.shapes.remove(lost)
            with self.assertRaisesRegex(ValueError, "丢失"):
                verify(done, broken, {"changes": [], "insertions": []}, {},
                       sync=False, mode="shared", start=1)
            opts.numbering = "first"
            opts.preview = None
            self.assertEqual(native_apply(deck_path, [], opts), 0)
            first_only = scan(deck_path)
            self.assertEqual([s.footers[0].text if s.footers else "" for s in first_only],
                             ["", "", "02", "", "03", "04"])
            with PowerPointDriver() as drv:
                drv.close(drv.open(str(deck_path), with_window=False))


    def test_automatic_history_keeps_other_pages_pending(self):
        os.environ["ACADECK_SINGLE_WINDOW"] = "0"
        os.environ["ACADECK_HIDE_PPT"] = "1"
        os.environ["ACADECK_WATCH"] = "0"
        with tempfile.TemporaryDirectory(prefix="acadeck-history-test-", ignore_cleanup_errors=True) as d:
            work = Path(d)
            deck_path = work / "fixture.pptx"
            with PowerPointDriver() as drv:
                deck = drv.new_presentation(13.333, 7.5)
                slides = [drv.add_slide(deck) for _ in range(3)]
                ids = [int(s.SlideID) for s in slides]
                for i, slide in enumerate(slides, 1):
                    drv.add_textbox(slide, 80, 60, 500, 45, text=f"原有标题 {i}",
                                    name="history-title", size=27)
                drv.save(deck, str(deck_path))
            opts = Namespace(sync=False, command="sync", outline=None, script=None,
                             numbering="shared", start=1, preview=None)
            with redirect_stderr(StringIO()) as log:
                native_apply(deck_path, [], opts)
            self.assertIn("还没有 Agent 快照", log.getvalue())
            baseline = RevisionHistory(deck_path, scan(deck_path), None)
            self.assertTrue(baseline.path.is_file())
            self.assertEqual(len(list(baseline.archive.glob("*.json.gz"))), 1)

            with PowerPointDriver() as drv:
                deck = drv.open(str(deck_path), with_window=False)
                left = deck.Slides.FindBySlideID(ids[1])
                right = deck.Slides.FindBySlideID(ids[2])
                left.Shapes("history-title").TextFrame.TextRange.Text = "真人在第二张改的标题"
                right.Shapes("history-title").TextFrame.TextRange.Text = "真人在第三张改的标题"
                right.Shapes("history-title").Left = 102
                notes_range(right).Text = "真人在第三张写的备注"
                self.assertFalse(deck.Saved)  # deliberately leave these live edits unsaved

            opts.command = "apply"
            plan = {"changes": [{"slide":ids[1], "shape":"history-title", "field":"top",
                               "before":60, "after":75}]}
            with redirect_stderr(StringIO()) as log:
                native_apply(deck_path, [("页面二", plan)], opts)
            target = log.getvalue()
            self.assertIn('"原有标题 2" → "真人在第二张改的标题"', target)
            self.assertNotIn("真人在第三张改的标题", target)
            after = scan(deck_path)
            self.assertEqual(after[2].title, "真人在第三张改的标题")
            self.assertEqual(lookup_shape(after[1], "history-title").bbox[1], 75)
            self.assertEqual(lookup_shape(after[2], "history-title").bbox[0], 102)

            from page_session import main as legacy
            saved_history = baseline.path.read_bytes()
            with redirect_stderr(StringIO()) as err, redirect_stdout(StringIO()) as out:
                self.assertEqual(legacy(["--deck",str(deck_path) , "--page" , "3" , "query" , "--json"]), 0)
            self.assertIsInstance(json.loads(out.getvalue()), list)
            self.assertIn('"原有标题 3" → "真人在第三张改的标题"', err.getvalue())
            self.assertIn("位置/尺寸", err.getvalue())
            self.assertIn("真人在第三张写的备注", err.getvalue())
            self.assertEqual(baseline.path.read_bytes(), saved_history)
            cli = subprocess.run([
                sys.executable, str(Path(__file__).with_name("native_revision.py")),
                "--deck", str(deck_path), "inspect", "--slide", str(ids[2]),
            ], check=True, capture_output=True, text=True, encoding="utf8")
            self.assertEqual(json.loads(cli.stdout)[0]["id"], ids[2])
            self.assertIn('"原有标题 3" → "真人在第三张改的标题"', cli.stderr)

            stale = {"changes": [{"slide":ids[2], "shape":"history-title", "field":"text",
                                "before":"原有标题 3", "after":"旧基准上的计划"}]}
            with redirect_stderr(StringIO()) as log:
                with self.assertRaisesRegex(ValueError, "已变"):
                    native_apply(deck_path, [("过期修改", stale)], opts)
            self.assertIn("真人在第三张改的标题", log.getvalue())
            self.assertEqual(baseline.path.read_bytes(), saved_history)

            current = {"changes": [{"slide":ids[2], "shape":"history-title", "field":"width",
                                  "before":500, "after":520}]}
            with redirect_stderr(StringIO()) as log:
                native_apply(deck_path, [("页面三", current)], opts)
            self.assertIn('"原有标题 3" → "真人在第三张改的标题"', log.getvalue())
            with redirect_stderr(StringIO()) as log:
                RevisionHistory(deck_path, scan(deck_path), {ids[2]}).report()
            self.assertIn("未发现人工修改", log.getvalue())
            self.assertEqual(len(list(baseline.archive.glob("*.json.gz"))), 3)
            with PowerPointDriver() as drv:
                drv.close(drv.open(str(deck_path), with_window=False))


if __name__ == "__main__":
    unittest.main()
