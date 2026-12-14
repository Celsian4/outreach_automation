"""Rate-limited client for the govinfo API (the only module that touches the network)."""
from __future__ import annotations

import json
import time
from collections import deque
from dataclasses import dataclass, field
from datetime import date
from typing import Callable, Iterator
from urllib.parse import parse_qs, urlparse

BASE = "https://api.govinfo.gov"
PAGE_SIZE = 1000
# (window seconds, govinfo's requests per window)
LIMITS = ((1.0, 40), (60.0, 1200), (3600.0, 36000))
BACKOFF = (1, 2, 4, 8, 16)


@dataclass
class Response:
    status: int
    headers: dict = field(default_factory=dict)
    body: bytes = b""


# transport(url, params, headers) -> Response
Transport = Callable[..., Response]


class GovInfoError(Exception):
    """A request failed for good; `.status` is the HTTP status (0 for network errors)."""

    def __init__(self, message: str, status: int = 0):
        super().__init__(message)
        self.status = status


def _httpx_transport(url: str, params: dict, headers: dict | None = None) -> Response:
    import httpx

    try:
        r = httpx.get(url, params=params, headers=headers, timeout=60.0, follow_redirects=True)
    except httpx.TransportError as e:
        raise ConnectionError(str(e)) from e
    return Response(r.status_code, dict(r.headers), r.content)


class GovInfo:
    """govinfo client: key in the X-Api-Key header, sliding-window rate limits, retries."""

    def __init__(self, key: str, *, transport: Transport | None = None, rate_share: float = 0.8,
                 clock=time.monotonic, sleep=time.sleep):
        self._key = key
        self._transport = transport or _httpx_transport
        self._clock = clock
        self._sleep = sleep
        self._windows = [(w, max(1, int(cap * rate_share)), deque()) for w, cap in LIMITS]

    # -- rate limiting ------------------------------------------------
    def _throttle(self) -> None:
        while True:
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
            self._sleep(wait)

    # -- requests -----------------------------------------------------
    def _get(self, url: str, params: dict | None = None) -> bytes:
        headers = {"X-Api-Key": self._key}
        last_status = 0
        for attempt in range(len(BACKOFF) + 1):
            self._throttle()
            try:
                r = self._transport(url, dict(params or {}), headers)
            except (OSError, TimeoutError) as e:
                last_status, retry_after, err = 0, None, str(e)
            else:
                if 200 <= r.status < 300:
                    return r.body
                last_status, err = r.status, f"HTTP {r.status}"
                if r.status not in (429, 503) and r.status < 500:
                    raise GovInfoError(f"{err} for {url}", r.status)
                retry_after = _retry_after(r.headers)
            if attempt == len(BACKOFF):
                break
            self._sleep(retry_after if retry_after is not None else BACKOFF[attempt])
        raise GovInfoError(f"{err} for {url} after {len(BACKOFF)} retries", last_status)

    def _json(self, url: str, params: dict | None = None) -> dict:
        return json.loads(self._get(url, params))

    def _pages(self, url: str, params: dict, key: str) -> Iterator[dict]:
        mark = "*"
        while True:
            data = self._json(url, {**params, "offsetMark": mark, "pageSize": PAGE_SIZE})
            yield from data.get(key) or []
            nxt = data.get("nextPage")
            if not nxt:
                return
            mark = (parse_qs(urlparse(nxt).query).get("offsetMark") or [None])[0]
            if not mark:
                raise GovInfoError(f"nextPage without offsetMark for {url}: {nxt}")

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


def _retry_after(headers: dict) -> float | None:
    for k, v in headers.items():
        if k.lower() == "retry-after":
            try:
                return max(0.0, float(v))
            except (TypeError, ValueError):
                return None
    return None
