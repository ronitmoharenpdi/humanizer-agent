"""
portal_usage.py: send usage events from an agent to the NP Digital AI Portal.

Feeds the portal's Admin -> Analytics page (who used which agent, what they
did, how long). Built so it can never break or slow down the agent:

  * every public function swallows all errors and returns immediately
  * events go into a small in-memory queue; one background thread sends them
  * a full queue drops events instead of growing
  * nothing is sent unless AGENT_LAUNCH_SECRET and AGENT_SLUG are set
  * USAGE_TRACKING=off switches it off completely

Uses only the Python standard library.

FastAPI / Starlette agent (add AFTER the portal gate, so it wraps it):

    from portal_usage import UsageMiddleware
    app.add_middleware(PortalGateMiddleware)
    app.add_middleware(UsageMiddleware)

Framework-free agent: call record_request(...) after each response.

Environment variables (the agent already has the first three for the gate):

    AGENT_LAUNCH_SECRET  same value as the portal; signs the events
    AGENT_SLUG           this agent's slug in the portal
    PORTAL_URL           e.g. https://np-digital-ai-agent-portal.vercel.app
    USAGE_TRACK_URL      optional: full URL of the portal's /api/track
    USAGE_TRACKING       optional: "off" to disable
"""

from __future__ import annotations

import base64
import hashlib
import hmac
import json
import os
import queue
import re
import threading
import time
import urllib.error
import urllib.request
from datetime import datetime, timezone
from http.cookies import SimpleCookie

COOKIE_NAME = "np_portal_session"
ALLOWED_DOMAIN = "neilpateldigital.in"
DEFAULT_PORTAL_URL = "https://np-digital-ai-agent-portal.vercel.app"

HEARTBEAT_SECONDS = 60           # at most one "still active" ping per person per minute
SEND_TIMEOUT = 4                 # seconds per HTTP call to the portal
MAX_QUEUE = 500
MAX_BATCH = 50

# Requests that are never worth tracking.
SKIP_PREFIXES = ("/static/", "/assets/", "/favicon", "/health", "/api/health", "/_next/", "/robots.txt")
SKIP_SUFFIXES = (".js", ".css", ".map", ".png", ".jpg", ".jpeg", ".gif", ".svg", ".ico", ".webp", ".woff", ".woff2", ".ttf")
DOWNLOAD_RE = re.compile(r"(\.(docx|pptx|xlsx|csv|pdf|zip|md)$)|(/download|/export)", re.I)
ID_SEGMENT_RE = re.compile(r"^(?=.*\d)[A-Za-z0-9_.-]{6,}$|^[0-9a-f-]{16,}$", re.I)


def _env(name: str, default: str = "") -> str:
    return os.environ.get(name, default).strip()


def _enabled() -> bool:
    return bool(_env("AGENT_LAUNCH_SECRET") and _env("AGENT_SLUG")) and _env("USAGE_TRACKING").lower() not in ("off", "0", "false", "no")


def _track_url() -> str:
    explicit = _env("USAGE_TRACK_URL")
    if explicit:
        return explicit
    base = (_env("PORTAL_URL") or DEFAULT_PORTAL_URL).rstrip("/")
    return base + "/api/track"


def _b64url_decode(value: str) -> bytes:
    return base64.urlsafe_b64decode(value + "=" * (-len(value) % 4))


def _b64url(raw: bytes) -> str:
    return base64.urlsafe_b64encode(raw).rstrip(b"=").decode()


def email_from_cookie_header(cookie_header: str | None) -> str | None:
    """The signed-in person's email from the portal-gate session cookie, or None."""
    try:
        secret = _env("AGENT_LAUNCH_SECRET")
        if not secret or not cookie_header:
            return None
        jar = SimpleCookie()
        jar.load(cookie_header)
        morsel = jar.get(COOKIE_NAME)
        if not morsel:
            return None
        payload_b64, signature = morsel.value.split(".", 1)
        expected = _b64url(hmac.new(secret.encode(), payload_b64.encode(), hashlib.sha256).digest())
        if not hmac.compare_digest(expected, signature):
            return None
        payload = json.loads(_b64url_decode(payload_b64))
        if int(payload.get("exp", 0)) < time.time():
            return None
        email = str(payload.get("sub", "")).lower()
        return email if email.endswith("@" + ALLOWED_DOMAIN) else None
    except Exception:  # noqa: BLE001 - tracking must never raise
        return None


def normalise_path(path: str) -> str:
    """'/api/jobs/20261027-113348-e17e94/report.docx' -> '/api/jobs/:id/report.docx'."""
    path = (path or "/").split("?", 1)[0]
    parts = [(":id" if ID_SEGMENT_RE.match(p) else p) for p in path.split("/")]
    return "/".join(parts)[:150] or "/"


# ---------------------------------------------------------------- sender

class _Sender:
    def __init__(self):
        self.q: "queue.Queue[dict]" = queue.Queue(maxsize=MAX_QUEUE)
        self.lock = threading.Lock()
        self.thread: threading.Thread | None = None
        self.last_beat: dict[str, float] = {}
        self.idle = threading.Event()
        self.idle.set()

    def put(self, event: dict) -> None:
        try:
            self.q.put_nowait(event)
            self.idle.clear()
            self._ensure_thread()
        except queue.Full:
            pass

    def _ensure_thread(self) -> None:
        with self.lock:
            if self.thread is None or not self.thread.is_alive():
                self.thread = threading.Thread(target=self._run, name="portal-usage", daemon=True)
                self.thread.start()

    def _run(self) -> None:
        while True:
            try:
                first = self.q.get(timeout=30)
            except queue.Empty:
                self.idle.set()
                continue
            batch = [first]
            while len(batch) < MAX_BATCH:
                try:
                    batch.append(self.q.get_nowait())
                except queue.Empty:
                    break
            self._send(batch)
            if self.q.empty():
                self.idle.set()

    def _send(self, events: list[dict]) -> None:
        try:
            secret = _env("AGENT_LAUNCH_SECRET")
            body = json.dumps({"agent": _env("AGENT_SLUG"), "events": events}, separators=(",", ":"), default=str)
            ts = str(int(time.time()))
            sig = _b64url(hmac.new(secret.encode(), f"{ts}.{body}".encode(), hashlib.sha256).digest())
            headers = {"Content-Type": "application/json", "x-np-signature": f"{ts}.{sig}", "User-Agent": "np-portal-usage/1"}
            url = _track_url()
            for _ in range(3):  # follow a domain redirect (e.g. old portal address) and keep it a signed POST
                req = urllib.request.Request(url, data=body.encode(), method="POST", headers=headers)
                try:
                    with _OPENER.open(req, timeout=SEND_TIMEOUT) as resp:  # noqa: S310 - fixed portal URL
                        resp.read(200)
                    return
                except urllib.error.HTTPError as exc:
                    location = exc.headers.get("Location", "") if exc.code in (301, 302, 303, 307, 308) else ""
                    if not location.startswith("https://"):
                        return
                    url = location if location.rstrip("/").endswith("/api/track") else location.rstrip("/") + "/api/track"
        except Exception:  # noqa: BLE001 - a lost event is fine; a crash is not
            pass

    def beat_due(self, email: str) -> bool:
        now = time.time()
        if now - self.last_beat.get(email, 0) < HEARTBEAT_SECONDS:
            return False
        self.last_beat[email] = now
        if len(self.last_beat) > 5000:
            self.last_beat.clear()
        return True

    def flush(self, timeout: float) -> None:
        self.idle.wait(timeout)


class _NoRedirect(urllib.request.HTTPRedirectHandler):
    """Don't let urllib turn our POST into a GET on redirect; _send follows it itself."""

    def redirect_request(self, req, fp, code, msg, headers, newurl):  # noqa: D401
        return None


_OPENER = urllib.request.build_opener(_NoRedirect)
_SENDER = _Sender()
_RECENT: dict[tuple, float] = {}


def track(email: str | None, kind: str, action: str | None = None, *, status: int | None = None,
          ms: float | None = None, meta: dict | None = None, dedupe_seconds: int = 0) -> None:
    """Queue one event. Never raises, never blocks.

    kind: 'action' | 'download' | 'error' | 'active'
    dedupe_seconds: skip identical events (same person, action, meta) within this window.
    """
    try:
        if not email or not _enabled():
            return
        if dedupe_seconds:
            key = (email, kind, action, json.dumps(meta or {}, sort_keys=True, default=str))
            now = time.time()
            if now - _RECENT.get(key, 0) < dedupe_seconds:
                return
            _RECENT[key] = now
            if len(_RECENT) > 5000:
                _RECENT.clear()
        event = {
            "email": email,
            "kind": kind,
            "at": datetime.now(timezone.utc).isoformat(),
        }
        if action:
            event["action"] = str(action)[:200]
        if status is not None:
            event["status"] = int(status)
        if ms is not None:
            event["ms"] = int(ms)
        if meta:
            event["meta"] = {str(k)[:40]: (v if isinstance(v, (int, float, bool)) else str(v)[:200]) for k, v in list(meta.items())[:10]}
        _SENDER.put(event)
    except Exception:  # noqa: BLE001
        pass


def record_request(method: str, path: str, cookie_header: str | None, status: int, ms: float,
                   email: str | None = None) -> None:
    """Classify one finished request and queue what's worth keeping. Never raises."""
    try:
        if not _enabled():
            return
        p = (path or "/").split("?", 1)[0]
        if p.startswith(SKIP_PREFIXES) or p.lower().endswith(SKIP_SUFFIXES):
            return
        who = email or email_from_cookie_header(cookie_header)
        if not who:
            return
        method = (method or "GET").upper()
        if _SENDER.beat_due(who):
            track(who, "active")
        action = f"{method} {normalise_path(p)}"
        if status >= 500:
            track(who, "error", action, status=status, ms=ms)
        elif method in ("POST", "PUT", "PATCH", "DELETE"):
            if status < 400:
                track(who, "download" if DOWNLOAD_RE.search(p) else "action", action, status=status, ms=ms)
        elif method == "GET" and DOWNLOAD_RE.search(p) and status < 400:
            track(who, "download", action, status=status, ms=ms)
    except Exception:  # noqa: BLE001
        pass


def flush(timeout: float = 0.5) -> None:
    """Wait up to `timeout` seconds for queued events to go out (serverless only)."""
    try:
        _SENDER.flush(timeout)
    except Exception:  # noqa: BLE001
        pass


def _on_serverless() -> bool:
    return bool(os.environ.get("VERCEL") or os.environ.get("AWS_LAMBDA_FUNCTION_NAME"))


class UsageMiddleware:
    """Pure ASGI middleware: measures each request, then hands it to record_request().

    skip: extra path regexes not to track as actions (e.g. noisy data calls).
    """

    def __init__(self, app, skip: list[str] | tuple[str, ...] = ()):
        self.app = app
        self.skip = [re.compile(s) for s in skip]

    async def __call__(self, scope, receive, send):
        if scope.get("type") != "http":
            return await self.app(scope, receive, send)

        started = time.perf_counter()
        status_box = {"status": 500}

        async def send_wrapper(message):
            if message.get("type") == "http.response.start":
                status_box["status"] = int(message.get("status", 500))
            await send(message)

        try:
            await self.app(scope, receive, send_wrapper)
        finally:
            try:
                path = scope.get("path", "/")
                cookie = None
                for name, value in scope.get("headers", []):
                    if name == b"cookie":
                        cookie = value.decode("latin-1")
                        break
                state = scope.get("state") or {}
                known = state.get("user") if isinstance(state, dict) else None
                if any(r.search(path) for r in self.skip):
                    # still counts as activity (time spent), not as an action
                    who = known or email_from_cookie_header(cookie)
                    if who and _enabled() and _SENDER.beat_due(who):
                        track(who, "active")
                else:
                    record_request(scope.get("method", "GET"), path, cookie, status_box["status"],
                                   (time.perf_counter() - started) * 1000,
                                   email=known if isinstance(known, str) else None)
                if _on_serverless():
                    # serverless may freeze right after the response: give a queued event a moment
                    # (returns at once when nothing is queued, i.e. on most page loads)
                    flush(0.5 if scope.get("method", "GET") != "GET" else 0.3)
            except Exception:  # noqa: BLE001
                pass
