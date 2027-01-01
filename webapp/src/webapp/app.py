"""The website: sign-in, batches, uploads, background check/build runs, zips and settings.

Every page needs a signed-in session except ``/login`` and ``/static/``. Each request opens
its own database connection. Uploads are never served back; only the zips a build made are.
"""
from __future__ import annotations

import ipaddress
import os
import re
import secrets
import shutil
import stat
import tempfile
import threading
from collections import OrderedDict, deque
from datetime import datetime
from pathlib import Path
from urllib.parse import quote

from fastapi import FastAPI, File, Form, Request, UploadFile
from fastapi.responses import FileResponse, JSONResponse, RedirectResponse, Response
from fastapi.staticfiles import StaticFiles
from fastapi.templating import Jinja2Templates
from starlette.concurrency import run_in_threadpool
from starlette.datastructures import MutableHeaders
from starlette.exceptions import HTTPException

from crecsearch.search import MAX_RUN_LENGTH
from templatemerge.fonts import FontError, parse_font
from templatemerge.msgfile import FileAdapter
from templatemerge.workbook import WorkbookError, write_starter

from . import auth, db
from .batches import (BATCHES, FILES, BatchStore, NotFound, UploadRejected, UploadResolver,
                      file_status, save_upload)
from .runs import AlreadyRunning, RunManager
from . import compare, corrections, history, pagepane, projects
from . import search as record_search

HERE = Path(__file__).parent
SESSION_COOKIE = "tm_session"
LOGIN_COOKIE = "tm_login"  # random value the sign-in form's CSRF token is bound to
TRUSTED_PROXIES_ENV = "TEMPLATEMERGE_TRUSTED_PROXIES"
DEFAULT_TRUSTED_PROXIES = "127.0.0.1/32,::1/128"
WORKBOOK_DIR = "workbook"
ZIPS = "zips"
WORKBOOK_TYPES = (".xlsx", ".xlsm")
XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
_MB = 1 << 20
# Suggestions for the batch page's Font box (any font name can be typed).
FONT_CHOICES = ["same as template", "Aptos", "Arial", "Calibri", "Cambria", "Georgia", "Segoe UI",
                "Tahoma", "Times New Roman", "Trebuchet MS", "Verdana"]
CORRECTION_BODY = 1024 * 1024  # one passage's corrected text, as a form sends it
SMALL_BODY = 64 * 1024  # sign-in, settings and button forms
FORM_OVERHEAD = _MB  # multipart headers and fields around the uploaded bytes
# Upper bounds, so one account can't switch off lockout or rate limiting, or lift the
# upload body cap to absurd sizes, for the whole site.
SETTING_MAX = {
    "batch_hours": 720,
    "session_hours": 168,
    "lockout_failures": 20,
    "lockout_minutes": 1440,
    "login_rate_attempts": 100,
    "login_rate_minutes": 1440,
    "max_file_mb": 200,
    "max_batch_mb": 1000,
    "max_zip_entries": 10000,
    "audit_days": 365,
    "search_meaning_pct": 100,
    "search_candidates": 10000,
    "search_results": 200,
    "search_focus_pct": 100,
    "search_match_threshold_pct": 100,
    "search_run_length": MAX_RUN_LENGTH,
    "search_run_weight_pct": 100,
    "search_year_from": 2100,
    "search_slow_ms": 600000,
    "update_hour": 23,
    "search_year_to": 2100,
    "search_keep": 5000,
    "search_history_keep": 5000,
    "search_kept_lists": 200,
    "search_page_cache_mb": 100000,
    "search_page_sharp_px": 4400,
    "search_pane_pct": 80,
    "search_passages": 3,
    "search_excerpt_chars": 2000,
    "search_page_wait_s": 600,
}
# Lower bounds where 1 isn't right (0% keyword-only, 0% pure meaning, midnight, no year limit,
# no past searches kept).
SETTING_MIN = {"search_meaning_pct": 0, "search_focus_pct": 0, "search_run_weight_pct": 0, "update_hour": 0,
               "search_year_from": 0, "search_year_to": 0, "search_slow_ms": 100,
               "search_history_keep": 0, "search_page_cache_mb": 50, "search_excerpt_chars": 50,
               "search_page_wait_s": 5, "search_page_sharp_px": 1100, "search_pane_pct": 0}
PANE_PCT_LEAST = 20  # a narrower page can't be used (0 is the standard width)
SETTING_FLAGS = ("search_hide_index_pages", "search_private_laws", "search_join_passages")  # tick boxes, stored "0" or "1"
SETTING_TEXT = ("helo_name", "search_default_sources", "search_corrector_name")
# one of a few named choices, as (stored value, what the page calls it); everything else is a whole number
SETTING_CHOICES = {"search_sort": tuple(record_search.SORT_LABELS.items()),
                   "search_sort_then": tuple(record_search.SORT_LABELS.items()),
                   "search_join_excerpt": tuple(record_search.JOIN_EXCERPTS.items())}
_SOURCE_NAME = re.compile(r"^[A-Za-z0-9._-]+$")
RATE_LIMITED_MESSAGE = ("Too many sign-in attempts from your network. "
                        "Wait a few minutes and try again.")
FORM_EXPIRED_MESSAGE = "The form expired. Reload the page and try again."
RUNNING_MESSAGE = "A check or build is running for this batch; wait for it to finish."

SECURITY_HEADERS = {
    "Strict-Transport-Security": "max-age=63072000; includeSubDomains",
    "Content-Security-Policy": ("default-src 'self'; frame-ancestors 'none'; base-uri 'none'; "
                                "form-action 'self'; object-src 'none'"),
    "X-Frame-Options": "DENY",
    "X-Content-Type-Options": "nosniff",
    "Referrer-Policy": "no-referrer",
    "Cross-Origin-Opener-Policy": "same-origin",
    "Permissions-Policy": "camera=(), microphone=(), geolocation=()",
}
_DOWNLOAD_PATH = re.compile(r"^/batches/[^/]+/(status|zips/.*)$|^/starter\.xlsx$|^/record/export\.xlsx$"
                            r"|^/record/page\.png$|^/record/projects/[^/]+/export\.xlsx$")
_UPLOAD_PATH = re.compile(r"^/batches(/[^/]+/files)?$")
_HOST_LABEL = re.compile(r"^[A-Za-z0-9](?:[A-Za-z0-9-]{0,61}[A-Za-z0-9])?$")
_ERROR_TEXT = {400: "That request couldn't be handled.", 403: FORM_EXPIRED_MESSAGE,
               404: "Not found.", 405: "That isn't allowed here.", 409: RUNNING_MESSAGE}

SETTING_LABELS = {
    "batch_hours": "Delete a batch this many hours after it was last used",
    "session_hours": "Sign people out after this many hours",
    "lockout_failures": "Lock an account after this many failed sign-ins",
    "lockout_minutes": "Keep an account locked for this many minutes",
    "login_rate_attempts": "Sign-in attempts allowed from one network address",
    "login_rate_minutes": "... within this many minutes",
    "max_file_mb": "Largest uploaded file (MB)",
    "max_batch_mb": "Most files one batch can hold (MB)",
    "max_zip_entries": "Most entries in one uploaded zip",
    "helo_name": "Sender name (HELO) for the address check (blank = site domain)",
    "audit_days": "Keep the sign-in and account log this many days",
    "search_meaning_pct": "Record search: percent weight on meaning (the rest is keywords)",
    "search_candidates": "Record search: passages considered per search",
    "search_results": "Record search: results shown at a time",
    "search_focus_pct": "Record search: percent weight on the best passage (the rest is debate focus)",
    "search_match_threshold_pct": "Record search: a passage matches at this percent of the best score",
    "search_run_length": "Record search: neighboring passages also scored together (1 = each passage on its own)",
    "search_run_weight_pct": "Record search: percent of the meaning weight that goes to neighboring passages together",
    "search_year_from": "Record search: first year filled in on the form (0 = no limit)",
    "search_year_to": "Record search: last year filled in on the form (0 = no limit)",
    "search_keep": "Record search: most results kept for one search",
    "search_default_sources": "Record search: sources ticked to begin with, separated by commas (blank = all)",
    "search_hide_index_pages": "Record search: hide index and table pages",
    "search_private_laws": "Record search: include private laws",
    "search_history_keep": "Record search: past searches remembered for each person",
    "search_kept_lists": "Record search: ranked lists kept in memory",
    "search_page_cache_mb": "Record search: space for page images (MB)",
    "search_page_wait_s": "Record search: longest wait for a page image to download (seconds)",
    "search_page_sharp_px": "Record search: most pixels across a page picture (a page dragged wider is drawn "
                            "sharper, up to this; 1,100 is the standard picture)",
    "search_pane_pct": "Record search: how wide the page opens beside the results, in percent of the width the two "
                       "share (0 = the standard width, or 20 to 80; dragging the line between them changes it in your own browser)",
    "search_passages": "Record search: passages shown for each result",
    "search_excerpt_chars": "Record search: length of an excerpt (characters)",
    "search_join_passages": "Record search: show passages that follow each other as one text with one citation",
    "search_join_excerpt": "Record search: of passages shown as one text, show",
    "search_corrector_name": "Record search: name on corrections made on a site without accounts",
    "search_sort": "Record search: sort results by",
    "search_sort_then": "Record search: then sort by (for results that tie on the first; also used when you "
                        "pick another order on the results page)",
    "search_slow_ms": "Record search: note searches slower than this many milliseconds",
    "update_hour": "Hour of day (0-23) the nightly Record update runs, in the site's time zone "
                   "(a change takes effect after running update.sh on the server)",
}


def _ts(now) -> float:
    return now.timestamp() if isinstance(now, datetime) else float(now)


def _parse_networks(text: str) -> list:
    nets = []
    for part in (text or "").split(","):
        part = part.strip()
        if part:
            nets.append(ipaddress.ip_network(part, strict=False))  # ValueError at startup
    return nets


def _ip(text: str):
    try:
        return ipaddress.ip_address(text.strip())
    except ValueError:
        return None


def _rate_key(address: str) -> str:
    """Rate-limit key: the address itself, or its /64 network for IPv6 (one subscriber's block)."""
    ip = _ip(address)
    if isinstance(ip, ipaddress.IPv6Address) and ip.ipv4_mapped is None:
        return str(ipaddress.IPv6Network((ip, 64), strict=False))
    if isinstance(ip, ipaddress.IPv6Address):
        return str(ip.ipv4_mapped)
    return address


class _RateLimiter:
    """Sliding-window count of sign-in attempts per client address (in memory).

    At most ``MAX_KEYS`` addresses are tracked; past that the least recently seen is dropped,
    so memory and work per call stay bounded.
    """

    MAX_KEYS = 10_000

    def __init__(self):
        self._hits: OrderedDict[str, list] = OrderedDict()  # key -> [deque of times, logged_until]
        self._lock = threading.Lock()

    def allow(self, key: str, now: float, limit: int, window: float) -> tuple[bool, bool]:
        """(allowed, log_this_refusal). A refusal is to be logged once per address per window."""
        with self._lock:
            entry = self._hits.get(key)
            if entry is None:
                while len(self._hits) >= self.MAX_KEYS:
                    self._hits.popitem(last=False)
                entry = self._hits[key] = [deque(), 0.0]
            else:
                self._hits.move_to_end(key)
            q = entry[0]
            while q and q[0] <= now - window:
                q.popleft()
            if len(q) >= limit:
                # refused attempts aren't counted, so the window does run out
                log = now >= entry[1]
                if log:
                    entry[1] = q[0] + window  # when this address may sign in again
                return False, log
            q.append(now)
            return True, False


class _Site:
    def __init__(self, data_dir: Path, secret: str, clock, trusted, local: bool = False):
        self.data_dir = Path(data_dir)
        self.secret = secret
        self.clock = clock
        self.trusted = trusted
        self.local = local  # the search site on one computer: no sign-in, this computer only
        self.local_token = secrets.token_urlsafe(32)  # stands in for a session; new at each start
        self.store = BatchStore(self.data_dir / BATCHES)
        self.limiter = _RateLimiter()
        self._locks: dict[str, threading.Lock] = {}
        self._locks_guard = threading.Lock()

    def connect(self):
        return db.connect(db.db_path(self.data_dir))

    def now(self):
        return self.clock()

    def setting_int(self, name: str) -> int:
        conn = self.connect()
        try:
            return int(db.get_setting(conn, name))
        finally:
            conn.close()

    def session_user(self, token: str | None) -> str | None:
        if not token:
            return None
        conn = self.connect()
        try:
            return auth.user_for_session(conn, token, now=self.now())
        finally:
            conn.close()

    def batch_lock(self, batch_id: str) -> threading.Lock:
        with self._locks_guard:
            return self._locks.setdefault(batch_id, threading.Lock())

    def drop_lock(self, batch_id: str) -> None:
        with self._locks_guard:
            self._locks.pop(batch_id, None)

    def client_ip(self, scope) -> str:
        """The client's address; X-Forwarded-For is believed only from a trusted proxy."""
        peer = (scope.get("client") or ("", 0))[0] or ""
        peer_ip = _ip(peer)
        if peer_ip is not None and any(peer_ip in net for net in self.trusted):
            values = [v.decode("latin-1") for k, v in scope.get("headers", [])
                      if k.lower() == b"x-forwarded-for"]
            if values:
                last = _ip(",".join(values).split(",")[-1])  # appended by our own proxy
                if last is not None:
                    return str(last)
        return str(peer_ip) if peer_ip is not None else (peer or "unknown")


class _TooLarge(Exception):
    pass


LOCAL_ONLY_MESSAGE = "This site only answers on this computer."
_LOOPBACK = (ipaddress.ip_address("127.0.0.1"), ipaddress.ip_address("::1"))
_LOCAL_HOSTS = ("127.0.0.1", "localhost", "[::1]")


def _local_refusal(scope) -> Response | None:
    """Local mode's answer to a request it will not serve, or None to go on. It serves this
    computer's own browser only: the caller's address and the name it asked for must both be
    this computer's (the name check stops another site's address being pointed here), and
    another site's page may link here but not fetch from here in the background."""
    headers = {k.lower(): v.decode("latin-1") for k, v in scope.get("headers", [])}
    host = headers.get(b"host", "").strip().lower()
    name = host[:host.index("]") + 1] if host.startswith("[") and "]" in host else host.split(":")[0]
    peer = _ip((scope.get("client") or ("", 0))[0] or "")
    background = (headers.get(b"sec-fetch-site") == "cross-site"
                  and headers.get(b"sec-fetch-mode", "navigate") != "navigate")
    if peer not in _LOOPBACK or name not in _LOCAL_HOSTS or background:
        return Response(LOCAL_ONLY_MESSAGE, status_code=403, media_type="text/plain")
    path = scope["path"]
    if path == "/":
        return RedirectResponse("/record", status_code=303)
    if not (path in ("/record", "/settings") or path.startswith(("/record/", "/static/"))):
        return Response(_ERROR_TEXT[404], status_code=404, media_type="text/plain")
    return None


class _Guard:
    """Security headers on every response, sign-in before any route, request body caps."""

    def __init__(self, app, site: _Site):
        self.app = app
        self.site = site

    async def __call__(self, scope, receive, send):
        if scope["type"] != "http":
            return await self.app(scope, receive, send)
        path = scope["path"]

        async def send_secure(message):
            if message["type"] == "http.response.start":
                headers = MutableHeaders(scope=message)
                for name, value in SECURITY_HEADERS.items():
                    headers[name] = value
                if not path.startswith("/static/") and not (path == "/record/page.png" and message["status"] == 200):
                    headers["Cache-Control"] = "no-store"   # a page picture says for itself how long it keeps
            await send(message)

        if self.site.local:
            refusal = _local_refusal(scope)
            if refusal is not None:
                return await refusal(scope, receive, send_secure)
            scope.setdefault("state", {})
            scope["state"]["user"] = "local"
            scope["state"]["token"] = self.site.local_token
        elif not (path == "/login" or path.startswith("/static/")):
            cookies = Request(scope).cookies
            token = cookies.get(SESSION_COOKIE)
            user = await run_in_threadpool(self.site.session_user, token)
            if user is None:
                if _DOWNLOAD_PATH.match(path):
                    response = Response("Sign in first.", status_code=401, media_type="text/plain")
                else:
                    response = RedirectResponse("/login", status_code=303)
                return await response(scope, receive, send_secure)
            scope.setdefault("state", {})
            scope["state"]["user"] = user
            scope["state"]["token"] = token

        if scope["method"] not in ("POST", "PUT", "PATCH"):
            return await self.app(scope, receive, send_secure)

        limit = CORRECTION_BODY if path == "/record/correct" else SMALL_BODY
        if _UPLOAD_PATH.match(path):
            limit = await run_in_threadpool(self.site.setting_int, "max_batch_mb") * _MB + FORM_OVERHEAD
        too_large = Response("That upload is too large for this site's limits.",
                             status_code=413, media_type="text/plain")
        declared = dict(scope.get("headers", [])).get(b"content-length")
        if declared is not None:
            try:
                if int(declared) > limit:
                    return await too_large(scope, receive, send_secure)
            except ValueError:
                return await Response("Bad request.", 400)(scope, receive, send_secure)

        state = {"count": 0, "over": False, "started": False}

        async def counted_receive():
            message = await receive()
            if message["type"] == "http.request":
                state["count"] += len(message.get("body", b""))
                if state["count"] > limit:
                    state["over"] = True
                    raise _TooLarge()
            return message

        async def guarded_send(message):
            if state["over"]:
                return  # the app's reply to a cut-off body is replaced by the 413 below
            state["started"] = True
            await send_secure(message)

        try:
            await self.app(scope, counted_receive, guarded_send)
        except _TooLarge:
            pass
        if state["over"] and not state["started"]:
            await too_large(scope, receive, send_secure)


# --- small helpers ----------------------------------------------------------------------

def _attachment(name: str) -> str:
    """Content-Disposition for a download, with an RFC 5987 UTF-8 name and an ASCII fallback."""
    fallback = "".join(c if 32 <= ord(c) < 127 and c not in '"\\' else "_" for c in name)
    return f"attachment; filename=\"{fallback}\"; filename*=UTF-8''{quote(name, safe='')}"


def _workbook(batch_dir: Path) -> Path | None:
    folder = batch_dir / WORKBOOK_DIR
    try:
        names = sorted(os.listdir(folder))
    except OSError:
        return None
    for name in names:
        path = folder / name
        if name.lower().endswith(WORKBOOK_TYPES) and not path.is_symlink() and path.is_file():
            return path
    return None


def _uploaded(batch_dir: Path) -> list[str]:
    files = batch_dir / FILES
    found = []
    for dirpath, dirnames, filenames in os.walk(files):
        dirnames[:] = sorted(d for d in dirnames if not d.startswith(".incoming-"))
        for name in sorted(filenames):
            found.append((Path(dirpath) / name).relative_to(files).as_posix())
    return found


def _remove_upload(files: Path, rel: str) -> None:
    """Delete one listed upload (a regular file inside ``files``) and any folders it leaves empty."""
    target = files.joinpath(*rel.split("/"))
    real_files = os.path.realpath(files)
    if not os.path.realpath(target).startswith(real_files + os.sep):
        raise HTTPException(404)
    try:
        if not stat.S_ISREG(os.lstat(target).st_mode):
            raise HTTPException(404)
        target.unlink()
    except FileNotFoundError:
        raise HTTPException(404) from None
    folder = target.parent
    while folder != files and os.path.realpath(folder).startswith(real_files + os.sep):
        try:
            folder.rmdir()  # only succeeds when empty
        except OSError:
            break
        folder = folder.parent


def _zips(batch_dir: Path) -> list[str]:
    try:
        names = os.listdir(batch_dir / ZIPS)
    except OSError:
        return []
    return sorted((n for n in names if n.lower().endswith(".zip") and not n.startswith(".")),
                  reverse=True)


def _report_errors(text: str | None) -> list[str]:
    """The lines under "Errors:" in a report's text."""
    if not text:
        return []
    lines = text.splitlines()
    try:
        start = lines.index("Errors:") + 1
    except ValueError:
        return []
    found = []
    for line in lines[start:]:
        if not line.strip():
            break
        found.append(line.strip())
    return found


def _has_errors(status) -> bool:
    return status.state == "failed" or bool(_report_errors(status.report_text))


def _validate_settings(form, names=None) -> tuple[dict[str, str], list[str]]:
    """Check a posted settings form: (values to store, messages). With ``names``, only those
    settings are read, so a page that changes a few of them can use the same rules."""
    values, errors = {}, []
    for name in db.DEFAULTS:
        if names is not None and name not in names:
            continue
        raw = form.get(name)
        text = raw.strip() if isinstance(raw, str) else ""
        label = SETTING_LABELS.get(name, name)
        if name in SETTING_FLAGS:  # an unticked box sends nothing
            values[name] = "1" if text == "1" else "0"
            continue
        if name in SETTING_CHOICES:
            if text not in dict(SETTING_CHOICES[name]):
                errors.append(f"{label}: choose one of {'the orders' if name.startswith('search_sort') else 'those'} listed.")
            else:
                values[name] = text
            continue
        if name == "search_default_sources":
            wanted = [part.strip() for part in text.split(",") if part.strip()]
            if len(text) > 2000 or not all(_SOURCE_NAME.match(part) for part in wanted):
                errors.append(f"{label}: enter source names (letters, digits, dots, dashes) "
                              "with commas between them, or leave it blank.")
            else:
                values[name] = ",".join(wanted)
            continue
        if name == "search_corrector_name":
            if not text or len(text) > 60 or not text.isprintable():
                errors.append(f"{label}: enter a name of up to 60 characters.")
            else:
                values[name] = text
            continue
        if name == "helo_name":
            labels = text.rstrip(".").split(".") if text else []
            if text and (len(text) > 253 or not all(_HOST_LABEL.match(p) for p in labels)):
                errors.append(f"{label}: enter a host name such as mail.example.com, or leave it blank.")
            else:
                values[name] = text.lower()
            continue
        low, top = SETTING_MIN.get(name, 1), SETTING_MAX[name]
        if not (text.isascii() and text.isdigit()) or not low <= int(text) <= top:
            errors.append(f"{label}: enter a whole number from {low:,} to {top:,}.")
        elif name == "search_pane_pct" and 0 < int(text) < PANE_PCT_LEAST:
            errors.append(f"{label}: enter 0, or a whole number from {PANE_PCT_LEAST} to {top}.")
        else:
            values[name] = str(int(text))
    if (not errors and "max_file_mb" in values and "max_batch_mb" in values
            and int(values["max_file_mb"]) > int(values["max_batch_mb"])):
        errors.append("The largest file can't be bigger than what a whole batch can hold.")
    return values, errors


# --- the application ----------------------------------------------------------------------

def create_app(data_dir: Path, *, secret: str, adapter_factory=FileAdapter, clock=datetime.now,
               trusted_proxies: str | None = None, record_home: Path | None = None,
               embedder_factory=None, local: bool = False, page_download=None, page_fetch=None,
               warm: bool = False) -> FastAPI:
    """Build the website. Refuses to start without a server secret of at least 16 characters.

    ``trusted_proxies``: comma-separated addresses/networks whose X-Forwarded-For is believed
    (default: $TEMPLATEMERGE_TRUSTED_PROXIES, else 127.0.0.1 and ::1).
    ``record_home``: the Record index folder (default: ``<data_dir>/record/current``).
    ``embedder_factory(model, dims)``: builds the query embedder, lazily, once (default: the
    real model; tests pass a fake).
    ``local``: the search site on one computer (see ``webapp.local``): no sign-in, answers only
    this computer's own browser, and only the Record search and its settings exist.
    ``page_download(url)``, ``page_fetch(url)``: fetch a GovInfo PDF / an Internet Archive page
    image for "See it on the page" (default: the real downloads; tests pass stand-ins).
    ``warm``: in local mode, load the search model in the background at start, so the first
    search does not wait for it (the status line reads "Loading the search model" meanwhile).
    """
    secret = auth.server_secret(secret)
    if trusted_proxies is None:
        trusted_proxies = os.environ.get(TRUSTED_PROXIES_ENV, DEFAULT_TRUSTED_PROXIES)
    site = _Site(Path(data_dir), secret, clock, _parse_networks(trusted_proxies), local=local)
    site.connect().close()  # create the database now, not on the first request

    app = FastAPI(docs_url=None, redoc_url=None, openapi_url=None)
    app.state.site = site
    app.state.runs = runs = RunManager(adapter_factory=adapter_factory)
    templates = Jinja2Templates(directory=str(HERE / "templates"))
    app.mount("/static", StaticFiles(directory=str(HERE / "static")), name="static")
    app.add_middleware(_Guard, site=site)
    record_dir = Path(record_home) if record_home is not None else site.data_dir / "record" / "current"
    app.state.record_home = record_dir
    shown_settings = [n for n in db.DEFAULTS if not local or n.startswith("search_")]

    def render(request: Request, name: str, context: dict | None = None, status_code: int = 200):
        token = getattr(request.state, "token", None)
        ctx = {"user": getattr(request.state, "user", None), "local": local,
               "layout": "record_base.html" if local else "base.html",
               "csrf": auth.csrf_token(token, secret=secret) if token else None}
        if local or name.startswith("record"):  # the search site's pages carry its status line
            ctx["status"] = app.state.record.status()
        ctx.update(context or {})
        return templates.TemplateResponse(request, name, ctx, status_code=status_code)

    def require_csrf(request: Request, value: str) -> None:
        if not auth.check_csrf(request.state.token, value, secret=secret):
            raise HTTPException(403)

    def owned(request: Request, batch_id: str) -> Path:
        try:
            return site.store.get(request.state.user, batch_id)
        except NotFound:
            raise HTTPException(404) from None

    def touch(request: Request, batch_id: str) -> None:
        try:
            site.store.touch(request.state.user, batch_id, now=site.now())
        except (NotFound, FileNotFoundError):  # deleted by another request meanwhile
            raise HTTPException(404) from None

    @app.exception_handler(HTTPException)
    async def http_error(request: Request, exc: HTTPException):
        message = _ERROR_TEXT.get(exc.status_code, "That request couldn't be handled.")
        if request.url.path.endswith("/status"):
            return JSONResponse({"detail": message}, status_code=exc.status_code)
        search_site = local or request.url.path == "/record" or request.url.path.startswith("/record/")
        return render(request, "record_base.html" if search_site else "base.html", {"error": message},
                      exc.status_code)

    app.state.record = record_search.add_routes(app, site=site, render=render, record_home=record_dir,
                                                embedder_factory=embedder_factory, warm=warm)
    app.state.corrections = corrections.add_routes(app, site=site, render=render, require_csrf=require_csrf,
                                                   search=app.state.record, watch=warm and local)
    app.state.pane = pagepane.add_routes(app, search=app.state.record, data_dir=site.data_dir,
                                         download=page_download, fetch=page_fetch, corrections=app.state.corrections,
                                         csrf=lambda request: auth.csrf_token(request.state.token, secret=secret))
    app.state.projects = projects.add_routes(app, site=site, render=render, require_csrf=require_csrf,
                                             search=app.state.record)
    history.add_routes(app, site=site, render=render, require_csrf=require_csrf)
    compare.add_routes(app, site=site, render=render, require_csrf=require_csrf, search=app.state.record,
                       validate=_validate_settings)

    # --- sign-in -------------------------------------------------------------------------

    def login_page(request: Request, *, message: str | None = None, status_code: int = 200):
        login_token = request.cookies.get(LOGIN_COOKIE) or ""
        fresh = not re.fullmatch(r"[A-Za-z0-9_-]{43}", login_token)
        if fresh:
            login_token = secrets.token_urlsafe(32)
        response = render(request, "login.html",
                          {"login_csrf": auth.csrf_token(login_token, secret=secret),
                           "message": message}, status_code)
        if fresh:
            response.set_cookie(LOGIN_COOKIE, login_token, max_age=3600, path="/login",
                                secure=True, httponly=True, samesite="strict")
        return response

    @app.get("/login")
    def login_get(request: Request):
        return login_page(request)

    @app.post("/login")
    def login_post(request: Request, username: str = Form(""), password: str = Form(""),
                   code: str = Form(""), csrf: str = Form("")):
        if not auth.check_csrf(request.cookies.get(LOGIN_COOKIE), csrf, secret=secret):
            return login_page(request, message=FORM_EXPIRED_MESSAGE, status_code=403)
        conn = site.connect()
        try:
            now = site.now()
            limit = int(db.get_setting(conn, "login_rate_attempts"))
            window = float(db.get_setting(conn, "login_rate_minutes")) * 60
            allowed, log = site.limiter.allow(_rate_key(site.client_ip(request.scope)),
                                              _ts(now), limit, window)
            if not allowed:
                if log:
                    db.audit(conn, "login refused (too many attempts from one address)", at=_ts(now))
                return login_page(request, message=RATE_LIMITED_MESSAGE, status_code=429)
            try:
                token = auth.verify_login(conn, username, password, code, now=now)
            except auth.LoginFailed as exc:
                return login_page(request, message=str(exc), status_code=401)
            auth.logout(conn, request.cookies.get(SESSION_COOKIE), now=now)  # end any older one
            hours = float(db.get_setting(conn, "session_hours"))
        finally:
            conn.close()
        response = RedirectResponse("/", status_code=303)
        response.set_cookie(SESSION_COOKIE, token, max_age=int(hours * 3600), path="/",
                            secure=True, httponly=True, samesite="strict")
        response.delete_cookie(LOGIN_COOKIE, path="/login", secure=True, httponly=True,
                               samesite="strict")
        return response

    @app.post("/logout")
    def logout(request: Request, csrf: str = Form("")):
        require_csrf(request, csrf)
        conn = site.connect()
        try:
            auth.logout(conn, request.state.token, now=site.now())
        finally:
            conn.close()
        response = RedirectResponse("/login", status_code=303)
        response.delete_cookie(SESSION_COOKIE, path="/", secure=True, httponly=True,
                               samesite="strict")
        return response

    # --- batches -----------------------------------------------------------------------------

    def batches_page(request: Request, *, message: str | None = None, status_code: int = 200):
        rows = []
        for info in site.store.list(request.state.user):
            wb = _workbook(info.path)
            rows.append({"id": info.id, "workbook": wb.name if wb else "(no workbook)",
                         "created": datetime.fromtimestamp(info.created),
                         "last_used": datetime.fromtimestamp(info.last_used)})
        return render(request, "batches.html", {"batches": rows, "message": message}, status_code)

    @app.get("/")
    def home(request: Request):
        return batches_page(request)

    def upload_limits() -> dict:
        conn = site.connect()
        try:
            return {"max_file": int(db.get_setting(conn, "max_file_mb")) * _MB,
                    "max_batch": int(db.get_setting(conn, "max_batch_mb")) * _MB,
                    "max_entries": int(db.get_setting(conn, "max_zip_entries"))}
        finally:
            conn.close()

    def save_workbook(batch_dir: Path, upload: UploadFile, limits: dict) -> str:
        name = upload.filename or ""
        if not name.lower().endswith(WORKBOOK_TYPES):
            raise UploadRejected("Upload the workbook as an .xlsx file.")
        staging = Path(tempfile.mkdtemp(prefix=".workbook-", dir=batch_dir))
        try:
            saved = save_upload(staging, name, upload.file, max_file=limits["max_file"],
                                max_batch=limits["max_file"], max_entries=1)
            new = staging / FILES / saved[0]
            folder = batch_dir / WORKBOOK_DIR
            folder.mkdir(exist_ok=True, mode=0o700)
            for old in folder.iterdir():
                old.unlink()
            os.replace(new, folder / new.name)
            return new.name
        finally:
            shutil.rmtree(staging, ignore_errors=True)

    @app.post("/batches")
    def new_batch(request: Request, csrf: str = Form(""), workbook: UploadFile | None = File(None)):
        require_csrf(request, csrf)
        if workbook is None or not workbook.filename:
            return batches_page(request, message="Choose the workbook (.xlsx) to start a batch.",
                                status_code=400)
        user = request.state.user
        batch_id = site.store.create(user, now=site.now())
        try:
            save_workbook(site.store.get(user, batch_id), workbook, upload_limits())
        except UploadRejected as exc:
            site.store.delete(user, batch_id)
            return batches_page(request, message=exc.message, status_code=400)
        return RedirectResponse(f"/batches/{batch_id}", status_code=303)

    def batch_page(request: Request, batch_id: str, batch_dir: Path, *,
                   message: str | None = None, status_code: int = 200, font: str | None = None):
        wb = _workbook(batch_dir)
        if font is None:
            try:
                font = site.store.font(request.state.user, batch_id)
            except NotFound:
                raise HTTPException(404) from None
        refs, wb_error = [], None
        if wb is not None:
            try:
                statuses = file_status(batch_dir, wb)
            except WorkbookError as exc:
                wb_error = f"The workbook can't be read: {exc}"
            else:
                resolve = UploadResolver(batch_dir / FILES)
                for ref, state in statuses:
                    candidates = []
                    if state == "ambiguous":
                        resolve(wb.parent, ref.text)
                        candidates = resolve.ambiguous.get(ref.text, [])
                    refs.append({"where": ref.where, "row": ref.row, "text": ref.text,
                                 "status": state, "candidates": candidates})
        status = runs.status(batch_dir)
        return render(request, "batch.html", {
            "batch_id": batch_id, "workbook": wb.name if wb else None, "workbook_error": wb_error,
            "refs": refs, "missing": sum(r["status"] != "found" for r in refs),
            "uploaded": _uploaded(batch_dir), "zips": _zips(batch_dir), "run": status,
            "errors": _report_errors(status.report_text), "has_errors": _has_errors(status),
            "message": message, "font": font, "font_choices": FONT_CHOICES}, status_code)

    @app.get("/batches/{batch_id}")
    def batch_get(request: Request, batch_id: str):
        batch_dir = owned(request, batch_id)
        touch(request, batch_id)
        return batch_page(request, batch_id, batch_dir)

    def running(batch_dir: Path) -> bool:
        return runs.status(batch_dir).state == "running"

    @app.post("/batches/{batch_id}/files")
    def batch_files(request: Request, batch_id: str, csrf: str = Form(""),
                    files: list[UploadFile] | None = File(None),
                    workbook: UploadFile | None = File(None)):
        require_csrf(request, csrf)
        batch_dir = owned(request, batch_id)
        chosen = [f for f in (files or []) if f.filename]
        if not chosen and not (workbook and workbook.filename):
            return batch_page(request, batch_id, batch_dir, message="Choose files to upload.",
                              status_code=400)
        limits = upload_limits()
        with site.batch_lock(batch_id):  # one upload at a time, so the batch limit holds
            batch_dir = owned(request, batch_id)  # it may have been deleted meanwhile
            if running(batch_dir):
                return batch_page(request, batch_id, batch_dir, message=RUNNING_MESSAGE,
                                  status_code=409)
            touch(request, batch_id)
            saved = []
            try:
                if workbook is not None and workbook.filename:
                    save_workbook(batch_dir, workbook, limits)
                for upload in chosen:
                    saved += save_upload(batch_dir, upload.filename, upload.file, **limits)
            except UploadRejected as exc:
                kept = f" (already saved: {', '.join(saved)})" if saved else ""
                return batch_page(request, batch_id, batch_dir, message=exc.message + kept,
                                  status_code=400)
        return RedirectResponse(f"/batches/{batch_id}", status_code=303)

    @app.post("/batches/{batch_id}/files/remove")
    def batch_file_remove(request: Request, batch_id: str, csrf: str = Form(""), path: str = Form("")):
        require_csrf(request, csrf)
        batch_dir = owned(request, batch_id)
        with site.batch_lock(batch_id):
            batch_dir = owned(request, batch_id)  # it may have been deleted meanwhile
            if running(batch_dir):
                return batch_page(request, batch_id, batch_dir, message=RUNNING_MESSAGE,
                                  status_code=409)
            if path not in _uploaded(batch_dir):  # only a name the page listed, never a path
                raise HTTPException(404)
            _remove_upload(batch_dir / FILES, path)
            touch(request, batch_id)
        return RedirectResponse(f"/batches/{batch_id}", status_code=303)

    def start(request: Request, batch_id: str, csrf: str, mode: str, font: str):
        require_csrf(request, csrf)
        batch_dir = owned(request, batch_id)
        font = " ".join(font.split())
        try:
            parse_font(font)
        except FontError as exc:
            return batch_page(request, batch_id, batch_dir, message=f"Font: {exc}.", status_code=400,
                              font=font)
        with site.batch_lock(batch_id):
            batch_dir = owned(request, batch_id)  # it may have been deleted meanwhile
            wb = _workbook(batch_dir)
            if wb is None:
                return batch_page(request, batch_id, batch_dir,
                                  message="Upload the workbook first.", status_code=400)
            touch(request, batch_id)
            try:
                site.store.set_font(request.state.user, batch_id, font)
            except NotFound:
                raise HTTPException(404) from None
            try:
                runs.start(batch_dir, wb, mode, font=font or None)
            except AlreadyRunning:
                return batch_page(request, batch_id, batch_dir, message=RUNNING_MESSAGE,
                                  status_code=409)
        return RedirectResponse(f"/batches/{batch_id}", status_code=303)

    @app.post("/batches/{batch_id}/check")
    def batch_check(request: Request, batch_id: str, csrf: str = Form(""), font: str = Form("")):
        return start(request, batch_id, csrf, "check", font)

    @app.post("/batches/{batch_id}/build")
    def batch_build(request: Request, batch_id: str, csrf: str = Form(""), font: str = Form("")):
        return start(request, batch_id, csrf, "build", font)

    @app.get("/batches/{batch_id}/status")
    def batch_status(request: Request, batch_id: str):
        status = runs.status(owned(request, batch_id))
        return {"state": status.state, "done": status.done, "total": status.total,
                "zip_name": status.zip_name, "has_errors": _has_errors(status)}

    @app.get("/batches/{batch_id}/zips/{name}")
    def batch_zip(request: Request, batch_id: str, name: str):
        batch_dir = owned(request, batch_id)
        if (not name.lower().endswith(".zip") or name.startswith(".")
                or any(c in name for c in "/\\\0") or name not in _zips(batch_dir)):
            raise HTTPException(404)
        path = batch_dir / ZIPS / name
        try:
            if not stat.S_ISREG(os.lstat(path).st_mode):
                raise HTTPException(404)
        except OSError:
            raise HTTPException(404) from None
        return FileResponse(path, media_type="application/zip",
                            headers={"Content-Disposition": _attachment(name)})

    @app.post("/batches/{batch_id}/delete")
    def batch_delete(request: Request, batch_id: str, csrf: str = Form("")):
        require_csrf(request, csrf)
        batch_dir = owned(request, batch_id)
        with site.batch_lock(batch_id):
            batch_dir = owned(request, batch_id)  # it may have been deleted meanwhile
            if running(batch_dir):
                return batch_page(request, batch_id, batch_dir, message=RUNNING_MESSAGE,
                                  status_code=409)
            try:
                site.store.delete(request.state.user, batch_id)
            except NotFound:
                raise HTTPException(404) from None
        site.drop_lock(batch_id)
        return RedirectResponse("/", status_code=303)

    # --- downloads and settings ---------------------------------------------------------------

    @app.get("/starter.xlsx")
    def starter():
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "Starter.xlsx"
            write_starter(path)  # also writes a Build.bat beside it, which is not served
            data = path.read_bytes()
        return Response(data, media_type=XLSX,
                        headers={"Content-Disposition": _attachment("Starter.xlsx")})

    def settings_page(request: Request, values: dict, *, errors=(), status_code: int = 200):
        fields = [{"name": n, "label": SETTING_LABELS.get(n, n), "value": values.get(n, ""),
                   "kind": ("flag" if n in SETTING_FLAGS else "text" if n in SETTING_TEXT
                            else "choice" if n in SETTING_CHOICES else "number"),
                   "choices": SETTING_CHOICES.get(n, ()),
                   "max": SETTING_MAX.get(n), "min": SETTING_MIN.get(n, 1)} for n in shown_settings]
        index_settings = record_search.index_settings(record_dir)
        return render(request, "settings.html",
                      {"fields": fields, "errors": list(errors), "index_settings": index_settings,
                       "not_indexed": record_search.NOT_INDEXED}, status_code)

    @app.get("/settings")
    def settings_get(request: Request):
        conn = site.connect()
        try:
            values = {n: db.get_setting(conn, n) for n in shown_settings}
        finally:
            conn.close()
        return settings_page(request, values)

    @app.post("/settings")
    async def settings_post(request: Request):
        form = await request.form()
        require_csrf(request, form.get("csrf") if isinstance(form.get("csrf"), str) else "")
        values, errors = _validate_settings(form, names=set(shown_settings))
        if errors:
            shown = {n: form.get(n) if isinstance(form.get(n), str) else "" for n in shown_settings}
            return settings_page(request, shown, errors=errors, status_code=400)

        def store():
            conn = site.connect()
            try:
                changed = [n for n, v in values.items() if db.get_setting(conn, n) != v]
                conn.execute("BEGIN")
                for name, value in values.items():
                    db.set_setting(conn, name, value)
                if changed:
                    db.audit(conn, f"settings changed by {request.state.user}: {', '.join(changed)}",
                             at=_ts(site.now()))
                conn.execute("COMMIT")
            except BaseException:
                if conn.in_transaction:
                    conn.execute("ROLLBACK")
                raise
            finally:
                conn.close()

        await run_in_threadpool(store)
        return RedirectResponse("/settings", status_code=303)

    return app
