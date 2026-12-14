"""Test doubles for crecsearch: no network, no model."""
from __future__ import annotations

import json
from urllib.parse import urlparse

from crecsearch.govinfo import Response


def ok(obj, status: int = 200) -> Response:
    """A JSON response."""
    return Response(status, {}, json.dumps(obj).encode())


def page(package_ids, next=None, key: str = "packages") -> Response:
    """A listing page; `next` is the offsetMark of the following page."""
    body: dict = {key: [{"packageId": p, "granuleId": p} for p in package_ids]}
    body["nextPage"] = f"https://api.govinfo.gov/x?offsetMark={next}&pageSize=1000" if next else None
    return ok(body)


class FakeTransport:
    """Routes keyed by URL path; a list value is consumed one Response per call."""

    def __init__(self, routes: dict):
        self.routes = {k: (list(v) if isinstance(v, list) else v) for k, v in routes.items()}
        self.calls: list[tuple[str, dict, dict]] = []

    def __call__(self, url: str, params: dict, headers: dict | None = None) -> Response:
        self.calls.append((url, dict(params), dict(headers or {})))
        path = urlparse(url).path
        if path not in self.routes:
            return Response(404, {}, b"")
        r = self.routes[path]
        if isinstance(r, list):
            if not r:
                raise AssertionError(f"route {path} exhausted")
            return r.pop(0)
        return r


class FakeClock:
    """A clock whose sleep advances it."""

    def __init__(self):
        self.now = 1000.0
        self.sleeps: list[float] = []

    def __call__(self) -> float:
        return self.now

    def sleep(self, s: float) -> None:
        self.sleeps.append(s)
        self.now += s
