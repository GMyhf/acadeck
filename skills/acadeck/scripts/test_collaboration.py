"""Integration checks for the live relay, Git review and a scratch PowerPoint."""
from concurrent.futures import ThreadPoolExecutor
import json
import os
from pathlib import Path
import tempfile
import threading
from urllib.error import HTTPError
from urllib.request import Request, urlopen
import unittest

from collaboration_git import asset_path, git, review
import live_powerpoint
from live_powerpoint import make_server
from live_protocol import FIELDS, Relay
from revision_plan import load
from revision_snapshot import scan


def move(jid, slide="256", shape="2", before=75, after=83):
    return {"id": jid, "kind": "apply", "changes": [
        {"slide": slide, "shape": shape, "field": "left", "before": before, "after": after}
    ]}


def result(job, value, status="applied"):
    row = job["changes"][0]
    return {"id": job["id"], "lease": job["lease"], "status": status, "snapshot": {
        row["slide"]: [{"id": row["shape"], "name": "sample", "fields": {row["field"]: value}}]
    }}


class RelayTests(unittest.TestCase):
    def test_http_room_pinning_and_two_parallel_agents(self):
        relay = Relay()
        keys = {"editor_token": "test-editor", "agent_token": "test-agent"}
        with make_server(("127.0.0.1", 0), relay, "https://example.test", keys) as server:
            thread = threading.Thread(target=server.serve_forever, daemon=True)
            thread.start()
            base = f"http://127.0.0.1:{server.server_port}"

            def send(path, body, role="agent"):
                auth = "Bearer " + keys[role + "_token"]
                request = Request(base + path, data=json.dumps({"room": "demo", **body}).encode(),
                                  headers={"Authorization": auth, "Content-Type": "application/json"})
                with urlopen(request, timeout=5) as response:
                    return json.load(response)

            try:
                editor = send("/editor/connect", {"document": "a"*64}, "editor")["editor"]
                with self.assertRaises(HTTPError):
                    send("/editor/connect", {"document": "b"*64}, "editor")
                with self.assertRaises(HTTPError):
                    send("/editor/next", {"editor": editor})
                with ThreadPoolExecutor(2) as workers:
                    received = list(workers.map(lambda i: send("/agent/submit", move(f"agent-{i}", str(256+i))),
                                                range(2)))
                self.assertEqual({j["status"] for j in received}, {"queued"})
                for _ in range(2):
                    active = send("/editor/next", {"editor": editor}, "editor")["job"]
                    self.assertIsNotNone(active)
                    self.assertIsNone(send("/editor/next", {"editor": editor}, "editor")["job"])
                    with self.assertRaises(HTTPError):
                        send("/editor/finish", {"editor": editor, **result(active, 15)}, "editor")
                    send("/editor/authorize", {"editor": editor, "id": active["id"], "lease": active["lease"]}, "editor")
                    send("/editor/finish", {"editor": editor, **result(active, 83)}, "editor")
                self.assertEqual(send("/agent/status", {"id": "agent-1"})["status"], "applied")
                queued = send("/agent/submit", move("agent-1", "257"))
                self.assertEqual(queued["status"], "applied")
                with urlopen(base + "/manifest.xml", timeout=5) as page:
                    self.assertIn(b"https://example.test/index.html", page.read())
            finally:
                server.shutdown()
                thread.join(5)

    def test_lost_writer_cannot_retry_and_pauses_following_jobs(self):
        time = [0.0]
        relay = Relay(clock=lambda: time[0])
        old = relay.connect("demo", "a"*64)["editor"]
        relay.submit("demo", move("first"))
        relay.submit("demo", move("following"))
        active = relay.next("demo", old)["job"]
        time[0] = 29
        self.assertEqual(relay.status("demo", "first")["status"], "needs-review")
        new = relay.connect("demo", "a"*64)["editor"]
        with self.assertRaisesRegex(ValueError, "expired"):
            relay.authorize("demo", old, active)
        self.assertIsNone(relay.next("demo", new)["job"])
        relay.resolve("demo", new, "first")
        self.assertEqual(relay.next("demo", new)["job"]["id"], "following")


class ServeStartupTests(unittest.TestCase):
    """serve() itself: TLS is stubbed so no certificate is needed."""

    def test_serve_writes_private_capability_file_once(self):
        from argparse import Namespace
        from unittest import mock

        class FakeContext:
            def __init__(self, *_):
                pass

            def load_cert_chain(self, *_):
                pass

            def wrap_socket(self, sock, server_side):
                return sock

        with tempfile.TemporaryDirectory(prefix="acadeck-serve-") as directory:
            settings = Path(directory) / "live.json"
            args = Namespace(public_url=None, port=0, bind="127.0.0.1", cert="c.pem", key="k.pem",
                             settings=settings)
            with mock.patch.object(live_powerpoint.ssl, "SSLContext", FakeContext), \
                    mock.patch.object(live_powerpoint.ThreadingHTTPServer, "serve_forever"), \
                    mock.patch("sys.stdout"), mock.patch("sys.stderr"):
                live_powerpoint.serve(args)
                keys = json.loads(settings.read_text(encoding="utf-8"))
                self.assertEqual(set(keys), {"url", "agent_token", "editor_token"})
                if os.name != "nt":
                    self.assertEqual(settings.stat().st_mode & 0o777, 0o600)
                with self.assertRaises(FileExistsError):
                    live_powerpoint.serve(args)
            self.assertEqual(json.loads(settings.read_text(encoding="utf-8")), keys)


class GitReviewTests(unittest.TestCase):
    def test_two_branches_and_pinned_pr_without_checkout(self):
        from pptx import Presentation
        from pptx.util import Pt
        with tempfile.TemporaryDirectory(prefix="acadeck-git-") as directory:
            root = Path(directory)
            old = Path.cwd()
            os.chdir(root)
            try:
                git("init", "-q", "-b", "main")
                git("config", "user.name", "Acadeck Test")
                git("config", "user.email", "test@example.invalid")
                (root / "readme.md").write_text("test repository", encoding="utf8")
                git("add", "readme.md")
                git("commit", "-qm", "base")
                p = Presentation()
                s = p.slides.add_slide(p.slide_layouts[6])
                shape = s.shapes.add_textbox(Pt(75), Pt(50), Pt(120), Pt(40))
                shape.text = "baseline"
                deck = root / "test.pptx"
                p.save(deck)
                sid, oid = s.slide_id, shape.shape_id
                base = deck.read_bytes()
                for branch, key, before, after in (
                    ("agent-a", "left", 75, 85), ("agent-b", "text", "baseline", "edited")
                ):
                    git("switch", "-q", "-c", branch, "main")
                    (root / "patches").mkdir(exist_ok=True)
                    (root / "patches" / f"{branch}.json").write_text(json.dumps({"changes": [
                        {"slide": sid, "shape": oid, "field": key, "before": before, "after": after}
                    ]}), encoding="utf8")
                    git("add", "--", "patches")
                    git("commit", "-qm", branch)
                git("switch", "-q", "main")
                git("update-ref", "refs/pull/7/head", "agent-b")
                git("remote", "add", "mirror", str(root))
                plan = root / ".acadeck" / "merged.json"
                info = review(deck, "main", ["agent-a"], [7], "mirror", plan)
                self.assertEqual(info["changes"], 2)
                self.assertEqual({row["field"] for row in load(plan)["changes"]}, {"left", "text"})
                self.assertEqual(git("branch", "--show-current").strip(), b"main")
                self.assertEqual(deck.read_bytes(), base)
                self.assertEqual(asset_path("patches/a.json", r"assets\image.png"), "patches/assets/image.png")
                with self.assertRaises(ValueError):
                    asset_path("patches/a.json", "../private.pptx")
            finally:
                os.chdir(old)


@unittest.skipUnless(os.environ.get("ACADECK_NATIVE_COLLAB_TEST") == "1", "set env to exercise real PowerPoint")
class NativeWriterSmoke(unittest.TestCase):
    def test_real_powerpoint_scratch_job_roundtrip(self):
        from argparse import Namespace
        from ppt_driver import PowerPointDriver
        from native_revision import native_apply
        os.environ["ACADECK_SINGLE_WINDOW"] = "0"
        os.environ["ACADECK_HIDE_PPT"] = "1"
        with tempfile.TemporaryDirectory(prefix="ppt-coedit-test-", ignore_cleanup_errors=True) as directory:
            path = Path(directory) / "test-only.pptx"
            with PowerPointDriver() as driver:
                p = driver.new_presentation(13.333, 7.5)
                slide = driver.add_slide(p)
                title = driver.add_textbox(slide, 75, 52, 310, 40,
                                           text="test title", name="aca-live:title")
                sid, oid = int(slide.SlideID), int(title.Id)
                driver.save(p, str(path))
            broker = Relay(ttl=120)
            editor = broker.connect("test", "a"*64)["editor"]
            broker.submit("test", move("agent-a", sid, oid))
            broker.submit("test", {"id": "agent-b", "kind": "apply", "changes": [
                {"slide": sid, "shape": oid, "field": "text", "before": "test title", "after": "updated title"}
            ]})
            try:
                for i in range(2):
                    job = broker.next("test", editor)["job"]
                    broker.authorize("test", editor, job)
                    opts = Namespace(command="apply", sync=False, numbering="shared", start=1,
                                     script=None, outline=None, preview=None)
                    changes = [{"slide": int(c["slide"]), "shape": int(c["shape"]),
                                "field": c["field"], "before": c["before"], "after": c["after"]}
                               for c in job["changes"]]
                    native_apply(path, [(job["id"], {"changes": changes})], opts)
                    actual = scan(path, check_package=True)[0].shapes[0]
                    fields = {"text": actual.text, **dict(zip(("left", "top", "width", "height"), actual.bbox))}
                    self.assertLessEqual(set(fields), FIELDS)
                    broker.finish("test", editor, {"id": job["id"], "lease": job["lease"],
                                                   "status": "applied", "snapshot": {
                        str(sid): [{"id": str(oid), "name": actual.name, "fields": fields}]
                    }})
                self.assertEqual(actual.text, "updated title")
                self.assertEqual(actual.bbox[0], 83)
            finally:
                with PowerPointDriver() as driver:
                    driver.close(driver.open(str(path), with_window=False))


if __name__ == "__main__":
    unittest.main()
