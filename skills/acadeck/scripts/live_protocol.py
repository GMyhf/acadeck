"""A queue for one Office.js writer and multiple concurrent Agent clients.

The queue's lease serializes Agent writes. PowerPoint still owns remote human
coauthoring and its conflict UI. Only named object fields may be edited.
"""
from __future__ import annotations

from collections import OrderedDict
from dataclasses import dataclass, field
import math
import re
import secrets
import threading
import time

FIELDS = {"text", "left", "top", "width", "height"}
TERMINAL = {"checked", "applied", "conflict", "rejected", "needs-review"}
IDENTIFIER = re.compile(r"[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}\Z")
DOCUMENT = re.compile(r"[0-9a-f]{64}\Z")
MAX_JOBS = 128


def identifier(value):
    if type(value) is not str or not IDENTIFIER.fullmatch(value):
        raise ValueError("ID must contain 1–128 letters, digits or ._:-")
    return value


def object_id(value):
    return identifier(str(value)) if type(value) is int else identifier(value)


def checked_value(name, value):
    if name == "text":
        if type(value) is not str or len(value) > 6000:
            raise ValueError("text values must be strings of at most 6000 characters")
        return value.replace("\r\n", "\n").replace("\r", "\n")
    if type(value) not in (int, float) or not math.isfinite(value) or abs(value) > 100_000:
        raise ValueError("geometry must be finite, in points")
    if name in {"width", "height"} and value <= 0:
        raise ValueError("width and height must be positive")
    return value


def same(name, before, after):
    if name == "text":
        return before == after
    return type(before) in (int, float) and abs(before - after) <= .025


def checked_job(body):
    kind = body["kind"]
    if kind == "inspect":
        if not isinstance(body.get("slides"), list):
            raise ValueError("inspect slides must be a list")
        slides = list(dict.fromkeys(object_id(s) for s in body["slides"]))
        if not 0 < len(slides) <= 10:
            raise ValueError("inspect requires 1–10 slide IDs")
        return {"kind": kind, "slides": slides}
    if kind != "apply":
        raise ValueError("job kind must be inspect or apply")
    rows = body["changes"]
    if body.get("insertions"):
        raise ValueError("slide insertion belongs in the offline native writer")
    if not isinstance(rows, list) or not 0 < len(rows) <= 32:
        raise ValueError("apply requires 1–32 field changes")
    changes, keys = [], set()
    for row in rows:
        slide, shape = object_id(row["slide"]), object_id(row["shape"])
        name = row["field"]
        key = slide, shape, name
        if name not in FIELDS or key in keys:
            raise ValueError("unsupported or repeated slide/object/field")
        keys.add(key)
        changes.append({"slide": slide, "shape": shape, "field": name,
                        "before": checked_value(name, row["before"]),
                        "after": checked_value(name, row["after"])})
    slides = list(dict.fromkeys(row["slide"] for row in changes))
    if len(slides) > 10:
        raise ValueError("apply may target at most 10 slides")
    return {"kind": kind, "slides": slides, "changes": changes}


def checked_snapshot(data, slides):
    if not isinstance(data, dict) or set(data) - set(slides):
        raise ValueError("editor snapshot is outside the requested slides")
    for key, rows in data.items():
        if not isinstance(rows, list) or len(rows) > 500:
            raise ValueError("invalid editor snapshot page")
        seen = set()
        for row in rows:
            sid = object_id(row["id"])
            if sid in seen:
                raise ValueError(f"repeated shape ID on slide {key}")
            seen.add(sid)
            fields = row["fields"]
            if (not isinstance(row.get("name"), str) or len(row["name"]) > 500
                    or not isinstance(fields, dict) or set(fields) - FIELDS):
                raise ValueError("invalid editor snapshot shape")
            for name, value in fields.items():
                checked_value(name, value)
    return data


@dataclass
class Job:
    id: str
    payload: dict
    status: str = "queued"
    lease: str = ""
    result: dict | None = None
    acknowledged: bool = False


@dataclass
class Room:
    document: str
    editor: str = ""
    connected_at: float = 0.0
    jobs: OrderedDict[str, Job] = field(default_factory=OrderedDict)
    saved: dict = field(default_factory=dict)


class Relay:
    def __init__(self, ttl=25.0, clock=time.monotonic):
        self.ttl, self.clock = ttl, clock
        self.rooms: dict[str, Room] = {}
        self.lock = threading.Lock()

    def expire(self, room):
        if room.editor and self.clock() - room.connected_at >= self.ttl:
            room.editor = ""
            for job in room.jobs.values():
                if job.status == "running":
                    job.status = "needs-review"
                    job.result = {"reason": "writer disconnected during the operation; inspect before resubmitting"}

    def get(self, key):
        room = self.rooms.get(identifier(key))
        if room is None:
            raise ValueError("unknown room, connect its PowerPoint task pane first")
        self.expire(room)
        return room

    def editor(self, room, token):
        if not room.editor or not secrets.compare_digest(room.editor, str(token)):
            raise ValueError("editor lease expired or belongs to another PowerPoint")
        room.connected_at = self.clock()

    def connect(self, key, document, editor=None):
        if type(document) is not str or not DOCUMENT.fullmatch(document):
            raise ValueError("invalid document fingerprint")
        with self.lock:
            key = identifier(key)
            if key not in self.rooms and len(self.rooms) >= 32:
                raise ValueError("relay room limit reached")
            room = self.rooms.setdefault(key, Room(document))
            self.expire(room)
            if room.document != document:
                raise ValueError("room is pinned to a different PowerPoint")
            if room.editor:
                self.editor(room, editor)
            else:
                room.editor = secrets.token_urlsafe(24)
                room.connected_at = self.clock()
            return {"editor": room.editor}

    def submit(self, key, body):
        with self.lock:
            payload = checked_job(body)
            room = self.get(key)
            jid = identifier(body["id"])
            old = room.jobs.get(jid)
            if old:
                if old.payload != payload:
                    raise ValueError("job ID already used for different changes")
                return self.summary(old)
            if not room.editor:
                raise ValueError("no connected PowerPoint writer for this room")
            if len(room.jobs) >= MAX_JOBS:
                raise ValueError("room job limit reached; restart the relay after finishing current jobs")
            job = room.jobs[jid] = Job(jid, payload)
            return self.summary(job)

    def next(self, key, token):
        with self.lock:
            room = self.get(key)
            self.editor(room, token)
            if any(job.status == "running" or (job.status == "needs-review" and not job.acknowledged)
                   for job in room.jobs.values()):
                return {"job": None}
            job = next((job for job in room.jobs.values() if job.status == "queued"), None)
            if not job:
                return {"job": None}
            job.status = "running"
            job.lease = secrets.token_urlsafe(24)
            baseline = {sid: room.saved[sid] for sid in job.payload["slides"] if sid in room.saved}
            return {"job": {"id": job.id, "lease": job.lease, **job.payload, "baseline": baseline}}

    def authorize(self, key, token, body):
        with self.lock:
            room = self.get(key)
            self.editor(room, token)
            job = room.jobs.get(identifier(body["id"]))
            if not job or job.status != "running" or not secrets.compare_digest(job.lease, str(body["lease"])):
                raise ValueError("job is no longer eligible to write")
            return {"authorized": True}

    def resolve(self, key, token, jid):
        with self.lock:
            room = self.get(key)
            self.editor(room, token)
            job = room.jobs.get(identifier(jid))
            if not job or job.status != "needs-review":
                raise ValueError("only uncertain writes can be acknowledged")
            job.acknowledged = True
            return {"acknowledged": job.id}

    def finish(self, key, token, body):
        with self.lock:
            room = self.get(key)
            self.editor(room, token)
            job = room.jobs.get(identifier(body["id"]))
            if not job or job.status != "running" or not secrets.compare_digest(job.lease, str(body["lease"])):
                raise ValueError("job is not held by this editor")
            status, snapshot = body["status"], body.get("snapshot", {})
            if status not in TERMINAL or (status == "checked" and job.payload["kind"] != "inspect") or (
                    status == "applied" and job.payload["kind"] != "apply"):
                raise ValueError("invalid result status")
            checked_snapshot(snapshot, job.payload["slides"])
            if status in {"checked", "applied"} and set(snapshot) != set(job.payload["slides"]):
                raise ValueError("successful read-back must cover all requested slides")
            if status == "applied":
                for row in job.payload["changes"]:
                    actual = next((s["fields"].get(row["field"]) for s in snapshot[row["slide"]]
                                   if s["id"] == row["shape"]), None)
                    if not same(row["field"], actual, row["after"]):
                        raise ValueError("applied result disagrees with the requested value")
                room.saved.update(snapshot)
            if status == "checked":
                for sid, rows in snapshot.items():
                    room.saved.setdefault(sid, rows)
            job.status, job.result = status, {
                "snapshot": snapshot, "details": body.get("details", []),
                "unverified": body.get("unverified", False),
            }
            return self.summary(job)

    def status(self, key, jid):
        with self.lock:
            room = self.get(key)
            job = room.jobs.get(identifier(jid))
            if not job:
                raise ValueError("unknown job")
            return self.summary(job)

    @staticmethod
    def summary(job):
        return {"id": job.id, "status": job.status, "result": job.result}
