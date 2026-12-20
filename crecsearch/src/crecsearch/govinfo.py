"""Rate-limited client for the govinfo API (the only module that touches the network)."""
from __future__ import annotations

import json
import os
import threading
import time
from collections import deque
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path
from typing import Callable, Iterator
from urllib.parse import parse_qs, urljoin, urlparse

BASE = "https://api.govinfo.gov"
KEY_HOST = "api.govinfo.gov"  # the only host the api key is ever sent to (https only)
MAX_REDIRECTS = 5
_REDIRECTS = (301, 302, 303, 307, 308)
KEY_FILE = Path("~/.config/crecsearch/govinfo_key").expanduser()
NO_KEY = "Set GOVINFO_API_KEY to your api.data.gov key."
PAGE_SIZE = 1000
# (window seconds, govinfo's requests per window)
LIMITS = ((1.0, 40), (60.0, 1200), (3600.0, 36000))
BACKOFF = (1, 2, 4, 8, 16)
RETRY_AFTER_MAX = 300.0   # seconds; a longer Retry-After is waited only this long
WAIT_STEP = 1.0           # with should_stop, waits are taken in steps this long


@dataclass
class Response:
    status: int
    headers: dict = field(default_factory=dict)
    body: bytes = b""


# transport(url, params, headers) -> Response
Transport = Callable[..., Response]


class GovInfoError(Exception):
    """A request failed for good; `.status` is the HTTP status (0 for network errors).
    `.transient` is True when it failed only after every retry (network error, 429, 5xx):
    govinfo may be unreachable rather than the request at fault."""

    def __init__(self, message: str, status: int = 0, *, transient: bool = False):
        super().__init__(message)
        self.status = status
        self.transient = transient


class Stopped(Exception):
    """`should_stop` returned True during a wait (not a GovInfoError: nothing failed)."""


_VERIFY = None


def tls_verify():
    """How httpx checks certificates: the operating system's trust store through `truststore`
    when it is installed (a network that inspects HTTPS adds its own root there, which Python's
    bundled roots don't have), else httpx's default."""
    global _VERIFY
    if _VERIFY is None:
        try:
            import ssl

            import truststore
            _VERIFY = truststore.SSLContext(ssl.PROTOCOL_TLS_CLIENT)
        except ImportError:
            _VERIFY = True
    return _VERIFY


def _httpx_transport(url: str, params: dict, headers: dict | None = None, *,
                    on_bytes: Callable[[int], None] | None = None) -> Response:
    """One GET, streamed: `on_bytes(n)` is told of each chunk as it arrives (so a long download's
    bytes count towards throughput while it runs, not only when it ends)."""
    import httpx

    want = None
    if (headers or {}).get("Range"):
        # a ranged request: read at most the bytes asked for, even if the server ignores
        # the Range header and answers 200 with the whole file
        want = int(headers["Range"].rsplit("-", 1)[1]) + 1
    try:
        # redirects are followed by GovInfo itself, so the key never follows one off KEY_HOST
        # params are merged into the URL's own query: httpx would replace that query with them,
        # even with an empty dict (an archive.org listing URL carries its query itself)
        target = httpx.URL(url).copy_merge_params(params) if params else httpx.URL(url)
        with httpx.stream("GET", target, headers=headers, timeout=60.0,
                          follow_redirects=False, verify=tls_verify()) as r:
            chunks, got = [], 0
            for chunk in r.iter_bytes():
                chunks.append(chunk)
                got += len(chunk)
                if on_bytes is not None:
                    on_bytes(len(chunk))
                if want is not None and got >= want:
                    break
            body = b"".join(chunks)
            return Response(r.status_code, dict(r.headers), body if want is None else body[:want])
    except httpx.TransportError as e:
        raise ConnectionError(str(e)) from e


class GovInfo:
    """govinfo client: key in the X-Api-Key header (only ever to https://api.govinfo.gov,
    redirects followed here so it never leaves that host), sliding-window rate limits, retries.

    `should_stop`, when set (the indexer sets it while it runs), is checked every WAIT_STEP
    seconds of any wait (rate limit, back-off, Retry-After); when it returns True the call
    raises Stopped, so a pause never waits out a long Retry-After.

    One client is shared by the indexer's download workers: the rate-limit windows are read
    and a request recorded under a lock (waits are taken outside it), so the limits hold
    across threads.

    Traffic, for the indexer's adaptive download concurrency (all thread-safe): `traffic()`
    is (bytes received, network errors) so far, bytes counted as they arrive with the default
    transport (at the end of each answer with another); every slow-down reply (429, or 503
    with Retry-After) is noted with the label the requesting thread last gave `label()`, and
    `take_slowdowns()` hands those labels over once."""

    def __init__(self, key: str, *, transport: Transport | None = None, rate_share: float = 0.8,
                 clock=time.monotonic, sleep=time.sleep,
                 should_stop: Callable[[], bool] | None = None):
        self._key = key
        self._transport = transport  # None: _httpx_transport, counting bytes as they arrive
        self._clock = clock
        self._sleep = sleep
        self.should_stop = should_stop
        self._windows = [(w, max(1, int(cap * rate_share)), deque()) for w, cap in LIMITS]
        self._lock = threading.Lock()  # guards _windows
        self._traffic_lock = threading.Lock()  # guards the counters below
        self._bytes = 0
        self._errors = 0
        self._slowdowns: list = []
        self._local = threading.local()

    # -- traffic --------------------------------------------------------
    def traffic(self) -> tuple[int, int]:
        """(bytes received, network errors) since this client was made."""
        with self._traffic_lock:
            return self._bytes, self._errors

    def label(self, value) -> None:
        """Label the calling thread's requests: a slow-down reply is noted with it."""
        self._local.label = value

    def take_slowdowns(self) -> list:
        """The labels of the slow-down replies since the last call (None: an unlabelled thread)."""
        with self._traffic_lock:
            out, self._slowdowns = self._slowdowns, []
        return out

    def _count_bytes(self, n: int) -> None:
        with self._traffic_lock:
            self._bytes += n

    def _wait(self, seconds: float) -> None:
        stop = self.should_stop
        if stop is None:
            self._sleep(seconds)
            return
        while True:
            if stop():
                raise Stopped("stopped while waiting for govinfo")
            if seconds <= 0:
                return
            step = min(seconds, WAIT_STEP)
            self._sleep(step)
            seconds -= step

    # -- rate limiting ------------------------------------------------
    def _throttle(self) -> None:
        while True:
            with self._lock:  # check and record as one step: no other thread slips in between
                now = self._clock()
                wait = 0.0
                for window, limit, stamps in self._windows:
                    while stamps and stamps[0] <= now - window:
                        stamps.popleft()
                    if len(stamps) >= limit:
                        wait = max(wait, stamps[0] + window - now)
                if wait <= 0:
                    for _, _, stamps in self._windows:
                        stamps.append(now)
                    return
            self._wait(wait)  # outside the lock: other workers' checks (and stops) go on

    # -- requests -----------------------------------------------------
    def _headers(self, url: str, extra: dict | None) -> dict:
        """The request headers: the api key only for https://api.govinfo.gov."""
        u = urlparse(url)
        key = {"X-Api-Key": self._key} if u.scheme == "https" and u.hostname == KEY_HOST else {}
        return {**key, **(extra or {})}

    def _request(self, url: str, params: dict | None, extra: dict | None) -> Response:
        """One request, following redirects by hand (the key is dropped off KEY_HOST)."""
        params = dict(params or {})
        for _ in range(MAX_REDIRECTS + 1):
            if self._transport is None:
                r = _httpx_transport(url, params, self._headers(url, extra), on_bytes=self._count_bytes)
            else:
                r = self._transport(url, params, self._headers(url, extra))
                self._count_bytes(len(r.body))
            location = next((v for k, v in r.headers.items() if k.lower() == "location"), None)
            if r.status not in _REDIRECTS or not location:
                return r
            url, params = urljoin(url, location), {}  # the new location carries its own query
        raise GovInfoError(f"more than {MAX_REDIRECTS} redirects for {url}", r.status)

    def _get(self, url: str, params: dict | None = None, extra: dict | None = None) -> bytes:
        last_status = 0
        for attempt in range(len(BACKOFF) + 1):
            self._throttle()
            try:
                r = self._request(url, params, extra)
            except (OSError, TimeoutError) as e:
                last_status, retry_after, err = 0, None, str(e)
                with self._traffic_lock:
                    self._errors += 1
            else:
                if 200 <= r.status < 300:
                    return r.body
                last_status, err = r.status, f"HTTP {r.status}"
                if r.status not in (429, 503) and r.status < 500:
                    raise GovInfoError(f"{err} for {url}", r.status)
                retry_after = _retry_after(r.headers)
                if r.status == 429 or (r.status == 503 and _has_retry_after(r.headers)):
                    with self._traffic_lock:  # govinfo asks us to slow down
                        self._slowdowns.append(getattr(self._local, "label", None))
            if attempt == len(BACKOFF):
                break
            self._wait(retry_after if retry_after is not None else BACKOFF[attempt])
        raise GovInfoError(f"{err} for {url} after {len(BACKOFF)} retries", last_status,
                           transient=True)

    def _json(self, url: str, params: dict | None = None) -> dict:
        body = self._get(url, params)
        try:
            return json.loads(body)
        except ValueError:  # JSONDecodeError and UnicodeDecodeError
            raise GovInfoError(f"answer for {url} is not JSON ({body[:60]!r})", 200) from None

    def _pages(self, url: str, params: dict, key: str) -> Iterator[dict]:
        mark = "*"
        seen = {mark}
        while True:
            data = self._json(url, {**params, "offsetMark": mark, "pageSize": PAGE_SIZE})
            yield from data.get(key) or []
            nxt = data.get("nextPage")
            if not nxt:
                return
            mark = (parse_qs(urlparse(nxt).query).get("offsetMark") or [None])[0]
            if not mark:
                raise GovInfoError(f"nextPage without offsetMark for {url}: {nxt}")
            if mark in seen:  # the same page again: paging would never end
                raise GovInfoError(f"offsetMark repeated by govinfo for {url}; listing stopped")
            seen.add(mark)

    # -- public API ---------------------------------------------------
    def published(self, collection: str, start: date, end: date) -> Iterator[dict]:
        """Package entries of a collection published between two dates."""
        url = f"{BASE}/published/{start.isoformat()}/{end.isoformat()}"
        return self._pages(url, {"collection": collection}, "packages")

    def granules(self, package_id: str) -> Iterator[dict]:
        """Granule entries of a package."""
        return self._pages(f"{BASE}/packages/{package_id}/granules", {}, "granules")

    def summary(self, package_id: str, granule_id: str | None = None) -> dict:
        """Package summary, or granule summary when granule_id is given."""
        path = f"/packages/{package_id}" + (f"/granules/{granule_id}" if granule_id else "") + "/summary"
        return self._json(BASE + path)

    def content(self, url: str) -> bytes:
        """Raw bytes of a content link from a summary's `download` block."""
        return self._get(url)

    def content_head(self, url: str, size: int = 1024) -> bytes:
        """The first `size` bytes of a content link (an HTTP Range request, reading no more
        than that): a small request down the same path as `content`, to probe it with."""
        return self._get(url, extra={"Range": f"bytes=0-{size - 1}"})[:size]


def _has_retry_after(headers: dict) -> bool:
    return any(k.lower() == "retry-after" for k in headers)


def _retry_after(headers: dict) -> float | None:
    for k, v in headers.items():
        if k.lower() == "retry-after":
            try:
                return min(RETRY_AFTER_MAX, max(0.0, float(v)))
            except (TypeError, ValueError):
                return None
    return None


def load_key(env=None, key_file: Path | None = None) -> str | None:
    """The api key from $GOVINFO_API_KEY, else the first line of the key file; None if neither."""
    env = os.environ if env is None else env
    key = (env.get("GOVINFO_API_KEY") or "").strip()
    path = Path(key_file) if key_file is not None else KEY_FILE
    if not key and path.is_file():
        lines = path.read_text().splitlines()
        key = lines[0].strip() if lines else ""
    return key or None
