#!/usr/bin/env python
"""Serve the PowerPoint task pane and submit guarded edits from Agent sessions."""
from __future__ import annotations

import argparse
from functools import partial
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
import json
import os
from pathlib import Path
import secrets
import ssl
import sys
import time
from urllib.error import HTTPError, URLError
from urllib.parse import urlsplit
from urllib.request import Request, urlopen
from uuid import uuid4
from xml.sax.saxutils import escape

from live_protocol import Relay, TERMINAL, identifier

ASSETS = Path(__file__).resolve().parent.parent / "assets" / "live"
MAX_BODY = 2_000_000
STATIC = {"index.html": "text/html", "host.mjs": "text/javascript", "transaction.mjs": "text/javascript",
          "icon.png": "image/png", "manifest.xml": "application/xml"}


class Handler(BaseHTTPRequestHandler):
    def __init__(self, *args, relay, public, keys, **kwargs):
        self.relay, self.public, self.keys = relay, public, keys
        super().__init__(*args, **kwargs)

    def reply(self, status, data, mode="application/json"):
        if mode == "application/json":
            data = json.dumps(data, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", mode if mode == "image/png" else mode + "; charset=utf-8")
        self.send_header("Content-Length", str(len(data)))
        self.send_header("Cache-Control", "no-store")
        self.send_header("X-Content-Type-Options", "nosniff")
        self.send_header("Referrer-Policy", "no-referrer")
        self.end_headers()
        self.wfile.write(data)

    def log_message(self, *args):
        pass  # presentation content and capabilities stay out of HTTP logs

    def do_GET(self):
        path = urlsplit(self.path).path
        name = path.lstrip("/") or "index.html"
        if name in STATIC:
            data = (ASSETS / name).read_bytes()
            if name == "manifest.xml":
                data = data.decode("utf-8").replace("{{BASE}}", escape(self.public)).encode("utf-8")
            self.reply(200, data, STATIC[name])
        else:
            self.reply(404, {"error": "not found"})

    def do_POST(self):
        if self.headers.get("Origin") not in (None, self.public):
            self.reply(403, {"error": "unexpected browser origin"})
            return
        path = urlsplit(self.path).path
        role = "editor_token" if path.startswith("/editor/") else "agent_token"
        got = self.headers.get("Authorization", "").encode("utf-8")
        expected = ("Bearer " + self.keys[role]).encode("utf-8")
        if not secrets.compare_digest(got, expected):
            self.reply(401, {"error": "invalid capability"})
            return
        try:
            size = int(self.headers.get("Content-Length", "0"))
            if not 0 < size <= MAX_BODY:
                raise ValueError("missing or oversized request")
            body = json.loads(self.rfile.read(size))
            if not isinstance(body, dict):
                raise ValueError("request must be a JSON object")
            room = body["room"]
            ops = {
                "/editor/connect": lambda: self.relay.connect(room, body["document"], body.get("editor")),
                "/editor/next": lambda: self.relay.next(room, body["editor"]),
                "/editor/finish": lambda: self.relay.finish(room, body["editor"], body),
                "/editor/authorize": lambda: self.relay.authorize(room, body["editor"], body),
                "/editor/ack": lambda: self.relay.resolve(room, body["editor"], body["id"]),
                "/agent/submit": lambda: self.relay.submit(room, body),
                "/agent/status": lambda: self.relay.status(room, body["id"]),
            }
            self.reply(200, ops[path]())
        except (KeyError, ValueError, TypeError, AttributeError, OverflowError) as exc:
            self.reply(400, {"error": str(exc)})


def make_server(address, relay, public, keys):
    server = ThreadingHTTPServer(address, partial(Handler, relay=relay, public=public, keys=keys))
    return server


def serve(args):
    proposed = args.public_url or f"https://localhost:{args.port}"
    parsed = urlsplit(proposed)
    if parsed.scheme != "https" or not parsed.hostname or parsed.path not in ("", "/") or parsed.query or parsed.fragment or parsed.username:
        raise ValueError("public URL must be an HTTPS origin")
    base = f"{parsed.scheme}://{parsed.netloc}"
    context = ssl.SSLContext(ssl.PROTOCOL_TLS_SERVER)
    context.load_cert_chain(args.cert, args.key)
    keys = {"url": base, "agent_token": secrets.token_urlsafe(32), "editor_token": secrets.token_urlsafe(32)}
    info = args.settings.resolve()
    info.parent.mkdir(parents=True, exist_ok=True)
    with make_server((args.bind, args.port), Relay(), base, keys) as host:
        host.socket = context.wrap_socket(host.socket, server_side=True)
        # Never overwrite an existing config or print capabilities to the log.
        flags = os.O_CREAT | os.O_EXCL | os.O_WRONLY
        with os.fdopen(os.open(info, flags, 0o600), "w", encoding="utf-8") as stream:
            json.dump(keys, stream, indent=2)
        print(f"PowerPoint manifest: {base}/manifest.xml\nCapability file: {info}", flush=True)
        try:
            host.serve_forever()
        finally:
            print("Relay stopped. Restart with a new capability file.", file=sys.stderr)


def call(config, endpoint, payload, cafile):
    req = Request(config["url"] + endpoint, data=json.dumps(payload).encode("utf-8"),
                  headers={"Content-Type": "application/json",
                           "Authorization": "Bearer " + config["agent_token"]})
    try:
        with urlopen(req, context=ssl.create_default_context(cafile=cafile), timeout=8) as response:
            return json.load(response)
    except HTTPError as exc:
        raise ValueError(json.load(exc).get("error", "relay rejected the request")) from exc


def main():
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument("--settings", type=Path, required=True, help="local JSON with URL and capabilities")
    cmds = p.add_subparsers(dest="cmd", required=True)
    run = cmds.add_parser("serve")
    run.add_argument("--cert", required=True)
    run.add_argument("--key", required=True)
    run.add_argument("--port", type=int, default=8743)
    run.add_argument("--bind", default="127.0.0.1")
    run.add_argument("--public-url")
    for name in ("inspect", "apply", "status"):
        sub = cmds.add_parser(name)
        sub.add_argument("--room", required=True, type=identifier)
        sub.add_argument("--ca", help="trusted local HTTPS certificate or CA bundle")
        sub.add_argument("--wait", type=float, default=0, help="seconds to wait for an editor")
        sub.add_argument("--id", required=name == "status", type=identifier)
        if name == "inspect":
            sub.add_argument("slides", nargs="+")
        if name == "apply":
            sub.add_argument("patch", type=Path)
    args = p.parse_args()
    try:
        if args.cmd == "serve":
            serve(args)
            return 0
        cfg = json.loads(args.settings.read_text(encoding="utf-8-sig"))
        jid = args.id or uuid4().hex
        base = {"room": args.room, "id": jid}
        if args.cmd != "status":
            patch = {} if args.cmd == "inspect" else json.loads(args.patch.read_text(encoding="utf-8-sig"))
            payload = {**patch, **base, "kind": args.cmd}
            if args.cmd == "inspect":
                payload["slides"] = args.slides
            result = call(cfg, "/agent/submit", payload, args.ca)
        else:
            result = call(cfg, "/agent/status", base, args.ca)
        deadline = time.monotonic() + max(0, args.wait)
        while result["status"] not in TERMINAL and time.monotonic() < deadline:
            time.sleep(.35)
            result = call(cfg, "/agent/status", base, args.ca)
        print(json.dumps(result, ensure_ascii=False, indent=2))
        return 2 if result["status"] in TERMINAL - {"applied", "checked"} else 0
    except (OSError, URLError, KeyError, ValueError) as exc:
        print(f"acadeck live: {exc}", file=sys.stderr)
        return 2
    except KeyboardInterrupt:
        return 130


if __name__ == "__main__":
    raise SystemExit(main())
