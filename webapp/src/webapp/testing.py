"""Helpers for the website's tests: a fixed clock, a fake template adapter and a signed-in
test client (shared by several test files; needs httpx, from the dev extra)."""
from __future__ import annotations

import re
from datetime import datetime, timedelta, timezone

from fastapi.testclient import TestClient

from templatemerge.model import TemplateInfo

SECRET = "test-secret-" + "x" * 32
PW = "correct horse battery"
XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


class Clock:
    def __init__(self):
        self.now = datetime(2026, 12, 3, 9, 0, 0, tzinfo=timezone.utc)

    def __call__(self):
        return self.now

    def advance(self, **kw):
        self.now += timedelta(**kw)


class AnyTemplateOutlook:
    """FakeOutlook-like adapter that reads any uploaded template that exists."""

    def read_template(self, path):
        if not path.is_file():
            raise RuntimeError("The file couldn't be opened")
        return TemplateInfo(path, "Hello {FirstName}", "<p>Hi {FirstName},</p>", True)

    def build(self, plan, out_path, fmt, drop_template_attachments):
        out_path.write_text(f"To: {'; '.join(plan.to)}\n\n{plan.html}", encoding="utf-8")
        return []


def new_client(app, client=("testclient", 50000)):
    return TestClient(app, base_url="https://testserver", follow_redirects=False, client=client)


def csrf_from(html):
    m = re.search(r'name="csrf" value="([^"]+)"', html)
    assert m, html
    return m.group(1)


def login(c, username="ann", password=PW, code=""):
    page = c.get("/login")
    return c.post("/login", data={"username": username, "password": password, "code": code,
                                  "csrf": csrf_from(page.text)})


def signed_in_client(app, username="ann", **kw):
    c = new_client(app, **kw)
    r = login(c, username)
    assert r.status_code == 303 and r.headers["location"] == "/", r.text
    return c


def token(c):
    return csrf_from(c.get("/").text)


def post(c, path, **data):
    return c.post(path, data={"csrf": token(c), **data})
