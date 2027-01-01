import html
import io
import re
import threading
import time
import zipfile

import openpyxl
from pathlib import Path
import pyotp
import pytest

from templatemerge.testing.helpers import make_wb
from webapp import app as webapp_app
from webapp import auth, batches, db
from webapp.app import create_app
from webapp.testing import (PW, SECRET, XLSX, AnyTemplateOutlook, csrf_from, login, new_client, post,
                            signed_in_client, token)

TEMPLATE_BYTES = b"TEMPLATE-CONTENT-never-served-7f3a"
LOGO_BYTES = b"LOGO-CONTENT-never-served-91bc"


@pytest.fixture
def app(data_dir, clock):
    return create_app(data_dir, secret=SECRET, adapter_factory=AnyTemplateOutlook, clock=clock)


@pytest.fixture
def client(app):
    return new_client(app)


@pytest.fixture
def signed_in(app):
    return signed_in_client(app)


def wb_bytes(tmp_path, *, name="Merge.xlsx", template="t.oft", files=("logo.png",), rows=None):
    folder = tmp_path / f"wb-{time.monotonic_ns()}"
    folder.mkdir()
    path = make_wb(folder, settings={"Template": template, "Output folder": "Out",
                                     "Output format": "oft"},
                   files=files, headers=("To", "FirstName"),
                   rows=rows if rows is not None else (("a@x.com", "Ann"),), name=name)
    return path.read_bytes()


def new_batch(c, tmp_path, **kw):
    name = kw.get("name", "Merge.xlsx")
    r = c.post("/batches", data={"csrf": token(c)},
               files={"workbook": (name, wb_bytes(tmp_path, **kw), XLSX)})
    assert r.status_code == 303, r.text
    m = re.fullmatch(r"/batches/([A-Za-z0-9_-]{22})", r.headers["location"])
    assert m, r.headers["location"]
    return m.group(1)


def upload(c, batch_id, *items, field="files"):
    page = c.get(f"/batches/{batch_id}")
    return c.post(f"/batches/{batch_id}/files", data={"csrf": csrf_from(page.text)},
                  files=[(field, item) for item in items])


def wait(c, batch_id):
    for _ in range(500):
        r = c.get(f"/batches/{batch_id}/status")
        assert r.status_code == 200
        if r.json()["state"] != "running":
            return r.json()
        time.sleep(0.01)
    raise AssertionError("run did not finish")


def ready_batch(c, tmp_path, **kw):
    batch_id = new_batch(c, tmp_path, **kw)
    r = upload(c, batch_id, ("t.oft", TEMPLATE_BYTES), ("logo.png", LOGO_BYTES))
    assert r.status_code == 303, r.text
    return batch_id


def build(c, batch_id):
    assert post(c, f"/batches/{batch_id}/build").status_code == 303
    return wait(c, batch_id)


# --- startup ---------------------------------------------------------------------------

@pytest.mark.parametrize("bad", ["", "short", None])
def test_create_app_refuses_missing_or_short_secret(tmp_path, bad, monkeypatch):
    monkeypatch.delenv("TEMPLATEMERGE_SECRET", raising=False)
    with pytest.raises(RuntimeError):
        create_app(tmp_path, secret=bad)


# --- sign-in required everywhere ------------------------------------------------------

BID = "A" * 22
PAGES = [("GET", "/"), ("POST", "/logout"), ("POST", "/batches"), ("GET", f"/batches/{BID}"),
         ("POST", f"/batches/{BID}/files"), ("POST", f"/batches/{BID}/check"),
         ("POST", f"/batches/{BID}/build"), ("POST", f"/batches/{BID}/delete"),
         ("POST", f"/batches/{BID}/files/remove"),
         ("GET", "/settings"), ("POST", "/settings"), ("GET", "/no-such-page"),
         ("GET", "/docs"), ("GET", "/openapi.json"), ("GET", "/redoc")]
DOWNLOADS = [("GET", f"/batches/{BID}/status"), ("GET", f"/batches/{BID}/zips/x.zip"),
             ("GET", "/starter.xlsx")]


@pytest.mark.parametrize("method,path", PAGES)
def test_every_page_needs_sign_in(client, method, path):
    r = client.request(method, path)
    assert r.status_code == 303 and r.headers["location"] == "/login"


@pytest.mark.parametrize("method,path", DOWNLOADS)
def test_json_and_downloads_need_sign_in(client, method, path):
    assert client.request(method, path).status_code == 401


def test_api_docs_are_not_served_even_signed_in(signed_in):
    for path in ("/docs", "/redoc", "/openapi.json"):
        assert signed_in.get(path).status_code == 404


def test_login_page_and_static_are_public(client):
    assert client.get("/login").status_code == 200
    assert client.get("/static/site.css").status_code == 200
    assert client.get("/static/progress.js").status_code == 200


def test_signed_in_user_sees_batches(signed_in):
    r = signed_in.get("/")
    assert r.status_code == 200 and "ann" in r.text


def test_expired_session_redirects_to_login(signed_in, clock):
    clock.advance(hours=13)
    r = signed_in.get("/")
    assert r.status_code == 303 and r.headers["location"] == "/login"


# --- sign-in, cookies, sessions ------------------------------------------------------

def test_cookie_flags(client):
    r = login(client)
    assert r.status_code == 303
    cookie = [v for k, v in r.headers.multi_items()
              if k == "set-cookie" and v.startswith("tm_session=")][0]
    lower = cookie.lower()
    assert "secure" in lower and "httponly" in lower and "samesite=strict" in lower
    assert "path=/" in lower


def test_login_cookie_flags_before_sign_in(client):
    r = client.get("/login")
    for k, v in r.headers.multi_items():
        if k == "set-cookie":
            lower = v.lower()
            assert "secure" in lower and "httponly" in lower and "samesite=strict" in lower


def test_wrong_password_gives_uniform_message_and_no_session(client):
    r = login(client, password="wrong password!!")
    assert r.status_code == 401
    assert auth.LOGIN_FAILED_MESSAGE in r.text
    assert "tm_session" not in client.cookies
    r2 = login(client, username="nobody")
    assert auth.LOGIN_FAILED_MESSAGE in r2.text


def test_login_with_authenticator_code(app, data_dir, clock):
    conn = db.connect(db.db_path(data_dir))
    uri = auth.add_user(conn, "cat", PW)
    conn.close()
    code = pyotp.parse_uri(uri).at(clock.now)
    c = new_client(app)
    assert login(c, "cat", PW, "000000" if code != "000000" else "111111").status_code == 401
    assert login(c, "cat", PW, code).status_code == 303


def test_login_requires_csrf(client):
    client.get("/login")
    r = client.post("/login", data={"username": "ann", "password": PW, "code": ""})
    assert r.status_code == 403
    assert "tm_session" not in client.cookies


def test_login_issues_fresh_token_and_ends_previous(app, data_dir, clock):
    c = signed_in_client(app)
    first = c.cookies["tm_session"]
    assert login(c).status_code == 303
    second = c.cookies["tm_session"]
    assert first != second
    conn = db.connect(db.db_path(data_dir))
    assert auth.user_for_session(conn, first, now=clock()) is None
    assert auth.user_for_session(conn, second, now=clock()) == "ann"
    conn.close()


def test_planted_session_cookie_is_replaced_on_login(app):
    c = new_client(app)
    c.cookies.set("tm_session", "attacker-chosen-value", domain="testserver.local")
    assert login(c).status_code == 303
    assert c.cookies["tm_session"] != "attacker-chosen-value"


def test_logout_deletes_session_server_side(app, data_dir, clock):
    c = signed_in_client(app)
    old = c.cookies["tm_session"]
    r = post(c, "/logout")
    assert r.status_code == 303 and r.headers["location"] == "/login"
    conn = db.connect(db.db_path(data_dir))
    assert auth.user_for_session(conn, old, now=clock()) is None
    assert any(e["event"] == "logout ann" for e in conn.execute("SELECT event FROM audit"))
    conn.close()
    replay = new_client(app)
    replay.cookies.set("tm_session", old, domain="testserver.local")
    assert replay.get("/").status_code == 303


# --- per-IP sign-in rate limit -------------------------------------------------------

def test_login_rate_limited_per_client_ip(app, clock):
    c = new_client(app, client=("203.0.113.5", 4000))
    for i in range(10):
        assert login(c, username=f"nobody{i}").status_code == 401
    r = login(c)  # right password, but too many attempts from this address
    assert r.status_code == 429 and "tm_session" not in c.cookies
    other = new_client(app, client=("203.0.113.6", 4000))
    assert login(other).status_code == 303
    clock.advance(minutes=11)
    assert login(c).status_code == 303


def test_rate_limit_uses_forwarded_for_only_from_trusted_proxy(app):
    proxy = new_client(app, client=("127.0.0.1", 4000))
    for i in range(10):
        page = proxy.get("/login")
        r = proxy.post("/login", data={"username": f"x{i}", "password": "p", "code": "",
                                       "csrf": csrf_from(page.text)},
                       headers={"X-Forwarded-For": f"10.0.0.{i}, 198.51.100.7"})
        assert r.status_code == 401
    page = proxy.get("/login")
    blocked = proxy.post("/login", data={"username": "ann", "password": PW, "code": "",
                                         "csrf": csrf_from(page.text)},
                         headers={"X-Forwarded-For": "198.51.100.7"})
    assert blocked.status_code == 429
    page = proxy.get("/login")
    fine = proxy.post("/login", data={"username": "ann", "password": PW, "code": "",
                                      "csrf": csrf_from(page.text)},
                      headers={"X-Forwarded-For": "198.51.100.8"})
    assert fine.status_code == 303

    direct = new_client(app, client=("203.0.113.9", 4000))
    for i in range(10):
        page = direct.get("/login")
        direct.post("/login", data={"username": f"y{i}", "password": "p", "code": "",
                                    "csrf": csrf_from(page.text)},
                    headers={"X-Forwarded-For": f"192.0.2.{i}"})
    page = direct.get("/login")
    r = direct.post("/login", data={"username": "ann", "password": PW, "code": "",
                                    "csrf": csrf_from(page.text)},
                    headers={"X-Forwarded-For": "192.0.2.200"})
    assert r.status_code == 429  # an untrusted peer can't dodge the limit with the header


def test_trusted_proxies_configurable(data_dir, clock):
    app = create_app(data_dir, secret=SECRET, adapter_factory=AnyTemplateOutlook, clock=clock,
                     trusted_proxies="172.18.0.0/16")
    proxy = new_client(app, client=("172.18.0.3", 4000))
    for i in range(10):
        page = proxy.get("/login")
        proxy.post("/login", data={"username": f"x{i}", "password": "p", "code": "",
                                   "csrf": csrf_from(page.text)},
                   headers={"X-Forwarded-For": "198.51.100.7"})
    page = proxy.get("/login")
    r = proxy.post("/login", data={"username": "ann", "password": PW, "code": "",
                                   "csrf": csrf_from(page.text)},
                   headers={"X-Forwarded-For": "198.51.100.8"})
    assert r.status_code == 303


def test_ipv6_clients_share_a_limit_per_64(app):
    for i in range(10):
        c = new_client(app, client=(f"2001:db8:1:2::{i + 1:x}", 4000))
        assert login(c, username=f"nobody{i}").status_code == 401
    same64 = new_client(app, client=("2001:db8:1:2:ffff::9", 4000))
    assert login(same64).status_code == 429
    other64 = new_client(app, client=("2001:db8:1:3::1", 4000))
    assert login(other64).status_code == 303


def test_rate_limiter_tracks_a_bounded_number_of_addresses(monkeypatch):
    from webapp import app as appmod
    monkeypatch.setattr(appmod._RateLimiter, "MAX_KEYS", 3)
    lim = appmod._RateLimiter()
    for n in range(10):
        assert lim.allow(f"10.0.0.{n}", 100.0, 1, 600)[0]
    assert len(lim._hits) == 3
    assert list(lim._hits) == ["10.0.0.7", "10.0.0.8", "10.0.0.9"]  # oldest evicted


def test_refused_logins_audited_once_per_address_per_window(app, data_dir, clock):
    c = new_client(app, client=("203.0.113.30", 1))
    for i in range(10):
        login(c, username=f"nobody{i}")
    for _ in range(5):
        assert login(c).status_code == 429

    def refusals():
        conn = db.connect(db.db_path(data_dir))
        try:
            return [r["event"] for r in conn.execute("SELECT event FROM audit")
                    if "too many attempts" in r["event"]]
        finally:
            conn.close()

    assert len(refusals()) == 1
    clock.advance(minutes=11)
    for i in range(10):
        login(c, username=f"again{i}")
    assert login(c).status_code == 429
    assert len(refusals()) == 2


def test_rate_limit_is_a_site_setting(app, data_dir):
    conn = db.connect(db.db_path(data_dir))
    db.set_setting(conn, "login_rate_attempts", "2")
    conn.close()
    c = new_client(app, client=("203.0.113.20", 1))
    login(c, username="x1")
    login(c, username="x2")
    assert login(c).status_code == 429


# --- CSRF -----------------------------------------------------------------------------

def test_post_without_csrf_rejected(signed_in, tmp_path):
    batch_id = new_batch(signed_in, tmp_path)
    for path, extra in [("/batches", {}), (f"/batches/{batch_id}/files", {}),
                        (f"/batches/{batch_id}/check", {}), (f"/batches/{batch_id}/build", {}),
                        (f"/batches/{batch_id}/delete", {}), ("/settings", {"batch_hours": "48"}),
                        ("/logout", {})]:
        for bad in ({}, {"csrf": "nope"}):
            r = signed_in.post(path, data={**extra, **bad})
            assert r.status_code == 403, path
    assert signed_in.get(f"/batches/{batch_id}").status_code == 200
    assert signed_in.get("/").status_code == 200  # still signed in
    assert 'value="24"' in signed_in.get("/settings").text


def test_csrf_token_of_another_session_rejected(app, tmp_path):
    a = signed_in_client(app, "ann")
    b = signed_in_client(app, "bob")
    batch_id = new_batch(a, tmp_path)
    r = a.post(f"/batches/{batch_id}/delete", data={"csrf": token(b)})
    assert r.status_code == 403


# --- security headers ----------------------------------------------------------------

def test_security_headers(signed_in, client, tmp_path):
    batch_id = new_batch(signed_in, tmp_path)
    responses = [signed_in.get("/"), signed_in.get(f"/batches/{batch_id}"),
                 signed_in.get(f"/batches/{batch_id}/status"), signed_in.get("/settings"),
                 signed_in.get(f"/batches/{'B' * 22}"), client.get("/login"), client.get("/"),
                 client.get("/static/site.css")]
    for r in responses:
        h = r.headers
        assert h["strict-transport-security"].startswith("max-age=")
        assert h["content-security-policy"].startswith("default-src 'self'")
        assert "frame-ancestors 'none'" in h["content-security-policy"]
        assert h["x-frame-options"] == "DENY"
        assert h["x-content-type-options"] == "nosniff"
        assert h["referrer-policy"] == "no-referrer"


def test_private_pages_not_cached(signed_in):
    assert "no-store" in signed_in.get("/").headers["cache-control"]


def test_no_inline_scripts_or_styles(signed_in, client, tmp_path):
    batch_id = ready_batch(signed_in, tmp_path)
    build(signed_in, batch_id)
    pages = [signed_in.get("/").text, signed_in.get(f"/batches/{batch_id}").text,
             signed_in.get("/settings").text, client.get("/login").text]
    post(signed_in, f"/batches/{batch_id}/check")  # page while running
    pages.append(signed_in.get(f"/batches/{batch_id}").text)
    wait(signed_in, batch_id)
    for page in pages:
        assert not re.search(r"<script(?![^>]*\bsrc=)", page)
        assert "<style" not in page and " style=" not in page
        assert not re.search(r"\son[a-z]+=", page)


# --- the main flow --------------------------------------------------------------------

def test_full_flow_upload_check_build_download(signed_in, tmp_path):
    batch_id = new_batch(signed_in, tmp_path)
    page = signed_in.get(f"/batches/{batch_id}").text
    assert "Merge.xlsx" in page
    assert "t.oft" in page and "logo.png" in page and "missing" in page.lower()

    r = upload(signed_in, batch_id, ("t.oft", TEMPLATE_BYTES), ("logo.png", LOGO_BYTES))
    assert r.status_code == 303 and r.headers["location"] == f"/batches/{batch_id}"
    page = signed_in.get(f"/batches/{batch_id}").text
    assert "missing" not in page.lower()

    assert post(signed_in, f"/batches/{batch_id}/check").status_code == 303
    status = wait(signed_in, batch_id)
    assert status["state"] == "done" and status["zip_name"] is None
    assert "ready to build" in signed_in.get(f"/batches/{batch_id}").text

    status = build(signed_in, batch_id)
    assert status["state"] == "done" and status["zip_name"].endswith(".zip")
    page = signed_in.get(f"/batches/{batch_id}").text
    assert status["zip_name"] in page
    r = signed_in.get(f"/batches/{batch_id}/zips/{status['zip_name']}")
    assert r.status_code == 200
    assert r.headers["content-type"] == "application/zip"
    assert r.headers["content-disposition"].startswith("attachment;")
    with zipfile.ZipFile(io.BytesIO(r.content)) as zf:
        assert sorted(zf.namelist()) == ["a@x.com.oft", "report.txt"]


def test_unicode_zip_name_uses_rfc5987(signed_in, tmp_path):
    batch_id = ready_batch(signed_in, tmp_path, name="Résumé.xlsx")
    status = build(signed_in, batch_id)
    assert status["zip_name"].startswith("Résumé ")
    from urllib.parse import quote
    r = signed_in.get(f"/batches/{batch_id}/zips/{quote(status['zip_name'])}")
    assert r.status_code == 200
    cd = r.headers["content-disposition"]
    assert "filename*=UTF-8''R%C3%A9sum%C3%A9%20" in cd
    assert 'filename="' in cd and "é" not in cd.split("filename*")[0]


def test_bad_zip_names_are_404(signed_in, tmp_path):
    batch_id = ready_batch(signed_in, tmp_path)
    build(signed_in, batch_id)
    for name in ["..%2Fbatch.json", "..%2Ffiles%2Ft.oft", "%2e%2e", "batch.json", "nope.zip",
                 ".hidden.zip", "..%5Cbatch.json"]:
        r = signed_in.get(f"/batches/{batch_id}/zips/{name}")
        assert r.status_code == 404, name


def test_uploads_are_never_served(signed_in, tmp_path):
    batch_id = ready_batch(signed_in, tmp_path)
    status = build(signed_in, batch_id)
    paths = ["/", f"/batches/{batch_id}", f"/batches/{batch_id}/status",
             f"/batches/{batch_id}/files", f"/batches/{batch_id}/files/t.oft",
             f"/batches/{batch_id}/files/logo.png", f"/batches/{batch_id}/zips/t.oft",
             f"/batches/{batch_id}/zips/..%2Ffiles%2Ft.oft",
             f"/batches/{batch_id}/zips/%2e%2e%2ffiles%2flogo.png",
             f"/static/..%2F..%2Fdata%2Fbatches%2F{batch_id}%2Ffiles%2Ft.oft",
             f"/batches/{batch_id}/builds", f"/batches/{batch_id}/workbook"]
    for path in paths:
        r = signed_in.get(path)
        assert TEMPLATE_BYTES not in r.content and LOGO_BYTES not in r.content, path
    # only the built zip carries them (here: neither, the fake builds plain text)
    assert signed_in.get(f"/batches/{batch_id}/zips/{status['zip_name']}").status_code == 200


def test_replace_workbook_and_reupload_same_name(signed_in, tmp_path):
    batch_id = ready_batch(signed_in, tmp_path)
    r = upload(signed_in, batch_id, ("Merge.xlsx", wb_bytes(tmp_path, template="other.oft"), XLSX),
               field="workbook")
    assert r.status_code == 303
    page = signed_in.get(f"/batches/{batch_id}").text
    assert "other.oft" in page and "missing" in page.lower()
    r = upload(signed_in, batch_id, ("OTHER.OFT", TEMPLATE_BYTES))
    assert r.status_code == 303
    assert "missing" not in signed_in.get(f"/batches/{batch_id}").text.lower()


def test_new_batch_requires_a_workbook(signed_in):
    r = signed_in.post("/batches", data={"csrf": token(signed_in)},
                       files={"workbook": ("notes.txt", b"hello", "text/plain")})
    assert r.status_code == 400 and "xlsx" in r.text
    assert "/batches/" not in signed_in.get("/").text  # no batch left behind


def test_unreadable_workbook_is_reported_not_500(signed_in):
    r = signed_in.post("/batches", data={"csrf": token(signed_in)},
                       files={"workbook": ("Merge.xlsx", b"not a workbook", XLSX)})
    assert r.status_code == 303
    page = signed_in.get(r.headers["location"])
    assert page.status_code == 200 and "can't be read" in html.unescape(page.text)


def test_ambiguous_uploads_named_on_batch_page(signed_in, tmp_path):
    batch_id = new_batch(signed_in, tmp_path, files=())
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w") as zf:
        zf.writestr("a/t.oft", b"1")
        zf.writestr("b/t.oft", b"2")
    assert upload(signed_in, batch_id, ("both.zip", buf.getvalue())).status_code == 303
    page = signed_in.get(f"/batches/{batch_id}").text
    assert "ambiguous" in page.lower() or "more than one" in page.lower()
    assert "a/t.oft" in page and "b/t.oft" in page


def test_batch_page_shows_no_server_paths(signed_in, tmp_path, data_dir):
    batch_id = new_batch(signed_in, tmp_path)
    build(signed_in, batch_id)
    batch_id2 = ready_batch(signed_in, tmp_path)
    status = build(signed_in, batch_id2)
    for bid in (batch_id, batch_id2):
        page = html.unescape(signed_in.get(f"/batches/{bid}").text)
        assert str(data_dir) not in page and "Workbook: Merge.xlsx" in page
    assert f"into {status['zip_name']}" in html.unescape(signed_in.get(f"/batches/{batch_id2}").text)


def test_done_with_errors_is_not_shown_as_success(signed_in, tmp_path):
    batch_id = new_batch(signed_in, tmp_path)  # nothing uploaded: template missing
    status = build(signed_in, batch_id)
    assert status["state"] == "done" and status["has_errors"] is True
    page = signed_in.get(f"/batches/{batch_id}").text
    assert "found errors" in page.lower()
    first_error = page.index("Template not found")
    assert first_error < page.index("Workbook: Merge.xlsx")
    assert "upload it on the batch page" in page


def test_failed_upload_shows_message(signed_in, tmp_path, data_dir):
    conn = db.connect(db.db_path(data_dir))
    db.set_setting(conn, "max_file_mb", "1")
    conn.close()
    batch_id = new_batch(signed_in, tmp_path)
    r = upload(signed_in, batch_id, ("big.bin", b"x" * (1024 * 1024 + 10)))
    assert r.status_code == 400 and "limit per file" in r.text
    assert "big.bin" not in signed_in.get(f"/batches/{batch_id}").text


def test_zip_entry_limit_from_settings(signed_in, tmp_path, data_dir):
    conn = db.connect(db.db_path(data_dir))
    db.set_setting(conn, "max_zip_entries", "2")
    conn.close()
    batch_id = new_batch(signed_in, tmp_path)
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w") as zf:
        for n in range(3):
            zf.writestr(f"f{n}.txt", b"1")
    r = upload(signed_in, batch_id, ("many.zip", buf.getvalue()))
    assert r.status_code == 400 and "more than 2 entries" in r.text


def test_request_body_over_batch_limit_refused_early(signed_in, tmp_path, data_dir):
    conn = db.connect(db.db_path(data_dir))
    db.set_setting(conn, "max_batch_mb", "1")
    db.set_setting(conn, "max_file_mb", "1")
    conn.close()
    batch_id = new_batch(signed_in, tmp_path)
    r = upload(signed_in, batch_id, ("big.bin", b"x" * (3 * 1024 * 1024)))
    assert r.status_code == 413


def test_concurrent_uploads_cannot_overshoot_batch_limit(app, tmp_path, data_dir, monkeypatch):
    conn = db.connect(db.db_path(data_dir))
    db.set_setting(conn, "max_batch_mb", "2")
    db.set_setting(conn, "max_file_mb", "2")
    conn.close()
    c1 = signed_in_client(app)
    batch_id = new_batch(c1, tmp_path, files=())
    c2 = signed_in_client(app)
    real = batches._copy_capped

    def slow(*a, **kw):
        time.sleep(0.3)
        return real(*a, **kw)

    monkeypatch.setattr(batches, "_copy_capped", slow)
    results = {}

    def go(c, name):
        results[name] = upload(c, batch_id, (name, b"x" * (1024 * 1024 + 512 * 1024))).status_code

    threads = [threading.Thread(target=go, args=(c1, "one.bin")),
               threading.Thread(target=go, args=(c2, "two.bin"))]
    for t in threads:
        t.start()
    for t in threads:
        t.join()
    assert sorted(results.values()) == [303, 400]


def test_upload_refused_while_running(signed_in, tmp_path, app):
    batch_id = ready_batch(signed_in, tmp_path)
    started, release = threading.Event(), threading.Event()

    class Slow(AnyTemplateOutlook):
        def read_template(self, path):
            started.set()
            release.wait(5)
            return super().read_template(path)

    app.state.runs._factory = Slow
    assert post(signed_in, f"/batches/{batch_id}/check").status_code == 303
    started.wait(5)
    try:
        r = upload(signed_in, batch_id, ("x.txt", b"1"))
        assert r.status_code == 409
        assert post(signed_in, f"/batches/{batch_id}/delete").status_code == 409
        r = post(signed_in, f"/batches/{batch_id}/build")
        assert r.status_code == 409
    finally:
        release.set()
    wait(signed_in, batch_id)


@pytest.mark.parametrize("action", ["files", "check", "build", "delete"])
def test_batch_deleted_while_waiting_for_lock_is_404(signed_in, tmp_path, app, action):
    batch_id = new_batch(signed_in, tmp_path)
    csrf = token(signed_in)
    site = app.state.site
    real = site.batch_lock

    def lock_after_delete(bid):
        lock = real(bid)
        site.store.delete("ann", bid)  # another request deleted it first
        return lock

    site.batch_lock = lock_after_delete
    kw = {"files": [("files", ("x.txt", b"1"))]} if action == "files" else {}
    r = signed_in.post(f"/batches/{batch_id}/{action}", data={"csrf": csrf}, **kw)
    assert r.status_code == 404
    assert not (site.store.root / batch_id).exists()


def test_delete_batch(signed_in, tmp_path):
    batch_id = new_batch(signed_in, tmp_path)
    r = post(signed_in, f"/batches/{batch_id}/delete")
    assert r.status_code == 303 and r.headers["location"] == "/"
    assert signed_in.get(f"/batches/{batch_id}").status_code == 404


# --- isolation ------------------------------------------------------------------------

def test_other_users_batch_is_404(app, tmp_path):
    a = signed_in_client(app, "ann")
    b = signed_in_client(app, "bob")
    batch_id = ready_batch(a, tmp_path)
    zip_name = build(a, batch_id)["zip_name"]
    missing = "C" * 22

    def same(path_fmt, method="GET", **kw):
        theirs = b.request(method, path_fmt.format(batch_id), **kw)
        none = b.request(method, path_fmt.format(missing), **kw)
        assert theirs.status_code == none.status_code == 404, path_fmt
        assert theirs.content == none.content
        assert TEMPLATE_BYTES not in theirs.content

    same("/batches/{}")
    same("/batches/{}/status")
    same("/batches/{}/zips/" + zip_name)
    csrf = token(b)
    same("/batches/{}/files", "POST", data={"csrf": csrf}, files=[("files", ("x.txt", b"1"))])
    same("/batches/{}/check", "POST", data={"csrf": csrf})
    same("/batches/{}/build", "POST", data={"csrf": csrf})
    same("/batches/{}/delete", "POST", data={"csrf": csrf})
    same("/batches/{}/files/remove", "POST", data={"csrf": csrf, "path": "t.oft"})
    assert (a.app.state.site.store.root / batch_id / "files" / "t.oft").is_file()
    assert batch_id not in b.get("/").text
    assert a.get(f"/batches/{batch_id}").status_code == 200
    assert a.get(f"/batches/{batch_id}/zips/{zip_name}").status_code == 200


# --- settings -------------------------------------------------------------------------

def test_settings_page_changes_retention(signed_in, data_dir):
    r = signed_in.get("/settings")
    assert r.status_code == 200 and 'value="24"' in r.text
    form = {k: db.DEFAULTS[k] for k in db.DEFAULTS}
    form["batch_hours"] = "48"
    r = post(signed_in, "/settings", **form)
    assert r.status_code == 303
    assert 'value="48"' in signed_in.get("/settings").text
    conn = db.connect(db.db_path(data_dir))
    assert db.get_setting(conn, "batch_hours") == "48"
    conn.close()


@pytest.mark.parametrize("name,value", [("batch_hours", "0"), ("batch_hours", "-1"),
                                        ("session_hours", "abc"), ("max_file_mb", "1.5"),
                                        ("lockout_failures", ""), ("max_batch_mb", "99999999"),
                                        ("helo_name", "bad host!"), ("helo_name", "a..b"),
                                        ("helo_name", "-x.com"), ("audit_days", "0")])
def test_settings_rejects_bad_values(signed_in, data_dir, name, value):
    form = {k: db.DEFAULTS[k] for k in db.DEFAULTS}
    form["batch_hours"] = "30"
    form[name] = value
    r = post(signed_in, "/settings", **form)
    assert r.status_code == 400
    conn = db.connect(db.db_path(data_dir))
    assert db.get_setting(conn, name) == db.DEFAULTS[name]
    assert db.get_setting(conn, "batch_hours") == "24"  # nothing stored at all
    conn.close()


@pytest.mark.parametrize("name,too_big,ok", [
    ("lockout_failures", "21", "20"), ("lockout_minutes", "1441", "1440"),
    ("login_rate_attempts", "101", "100"), ("login_rate_minutes", "1441", "1440"),
    ("session_hours", "169", "168"), ("batch_hours", "721", "720"),
    ("max_file_mb", "201", "200"), ("max_batch_mb", "1001", "1000"),
    ("max_zip_entries", "10001", "10000"), ("audit_days", "366", "365")])
def test_settings_have_upper_bounds(signed_in, data_dir, name, too_big, ok):
    form = {k: db.DEFAULTS[k] for k in db.DEFAULTS}
    form["max_file_mb"] = "1"
    form[name] = too_big
    r = post(signed_in, "/settings", **form)
    assert r.status_code == 400 and f"from 1 to {int(ok):,}" in html.unescape(r.text)
    conn = db.connect(db.db_path(data_dir))
    assert db.get_setting(conn, name) == db.DEFAULTS[name]
    conn.close()
    form[name] = ok
    assert post(signed_in, "/settings", **form).status_code == 303


def test_settings_accepts_hostname(signed_in, data_dir):
    form = {k: db.DEFAULTS[k] for k in db.DEFAULTS}
    form["helo_name"] = "mail.example.com"
    assert post(signed_in, "/settings", **form).status_code == 303
    conn = db.connect(db.db_path(data_dir))
    assert db.get_setting(conn, "helo_name") == "mail.example.com"
    conn.close()


SEARCH_PAGE_DEFAULTS = {
    "search_year_from": "0", "search_year_to": "0", "search_keep": "500", "search_default_sources": "",
    "search_hide_index_pages": "1", "search_private_laws": "0", "search_history_keep": "200",
    "search_kept_lists": "20", "search_page_cache_mb": "2000", "search_page_sharp_px": "2200",
    "search_pane_pct": "0", "search_passages": "1",
    "search_excerpt_chars": "300", "search_page_wait_s": "120", "search_corrector_name": "Carter",
    "search_sort": "relevance", "search_sort_then": "relevance",
    "search_join_passages": "1", "search_join_excerpt": "between"}


def _setting(data_dir, name):
    conn = db.connect(db.db_path(data_dir))
    try:
        return db.get_setting(conn, name)
    finally:
        conn.close()


def test_search_page_defaults_are_settings(signed_in, data_dir):
    assert {n: _setting(data_dir, n) for n in SEARCH_PAGE_DEFAULTS} == SEARCH_PAGE_DEFAULTS
    page = signed_in.get("/settings").text
    for name in SEARCH_PAGE_DEFAULTS:
        assert f'name="{name}"' in page
    assert '<input type="checkbox" name="search_hide_index_pages" value="1" checked>' in page
    assert '<input type="checkbox" name="search_private_laws" value="1">' in page
    assert '<input name="search_default_sources" value="">' in page  # text, not a number box
    assert "Record search: results shown at a time" in page
    assert "Record search: first year filled in on the form (0 = no limit)" in page
    assert '<input type="checkbox" name="search_join_passages" value="1" checked>' in page
    assert set(webapp_app.SETTING_FLAGS) == {"search_hide_index_pages", "search_private_laws", "search_join_passages"}
    assert set(webapp_app.SETTING_TEXT) == {"helo_name", "search_default_sources", "search_corrector_name"}
    assert set(webapp_app.SETTING_CHOICES) == {"search_sort", "search_sort_then", "search_join_excerpt"}
    numbers = set(db.DEFAULTS) - set(webapp_app.SETTING_FLAGS) - set(webapp_app.SETTING_TEXT) - set(webapp_app.SETTING_CHOICES)
    assert numbers == set(webapp_app.SETTING_MAX)   # every other setting is a whole number with a top
    assert all(webapp_app.SETTING_LABELS[n].startswith("Record search: ") for n in SEARCH_PAGE_DEFAULTS)


def test_flag_settings_store_ticked_and_unticked(signed_in, data_dir):
    form = {k: v for k, v in db.DEFAULTS.items() if k not in webapp_app.SETTING_FLAGS}
    form["search_private_laws"] = "1"  # ticked; an unticked box sends nothing at all
    assert post(signed_in, "/settings", **form).status_code == 303
    assert _setting(data_dir, "search_hide_index_pages") == "0"
    assert _setting(data_dir, "search_private_laws") == "1"
    page = signed_in.get("/settings").text
    assert '<input type="checkbox" name="search_hide_index_pages" value="1">' in page
    assert '<input type="checkbox" name="search_private_laws" value="1" checked>' in page


def test_a_refused_settings_form_keeps_its_ticks(signed_in):
    form = {k: v for k, v in db.DEFAULTS.items() if k not in webapp_app.SETTING_FLAGS}
    r = post(signed_in, "/settings", **dict(form, search_private_laws="1", batch_hours="0"))
    assert r.status_code == 400
    assert '<input type="checkbox" name="search_private_laws" value="1" checked>' in r.text
    assert '<input type="checkbox" name="search_hide_index_pages" value="1">' in r.text


def test_default_sources_setting_is_a_tidy_list_of_names(signed_in, data_dir):
    form = dict(db.DEFAULTS, search_default_sources=" globe , statutes ,")
    assert post(signed_in, "/settings", **form).status_code == 303
    assert _setting(data_dir, "search_default_sources") == "globe,statutes"
    r = post(signed_in, "/settings", **dict(db.DEFAULTS, search_default_sources="a b;c"))
    assert r.status_code == 400
    assert webapp_app.SETTING_LABELS["search_default_sources"] in html.unescape(r.text)
    assert _setting(data_dir, "search_default_sources") == "globe,statutes"
    assert post(signed_in, "/settings", **dict(db.DEFAULTS, search_default_sources="")).status_code == 303
    assert _setting(data_dir, "search_default_sources") == ""


@pytest.mark.parametrize("name,bad,ok", [
    ("search_passages", ["0", "4"], ["1", "3"]), ("search_keep", ["0", "5001"], ["1", "5000"]),
    ("search_history_keep", ["5001", "-1"], ["0", "5000"]), ("search_kept_lists", ["0", "201"], ["1", "200"]),
    ("search_page_cache_mb", ["49", "100001"], ["50", "100000"]),
    ("search_page_wait_s", ["4", "601"], ["5", "600"]),
    ("search_page_sharp_px", ["1099", "4401", ""], ["1100", "4400"]),
    ("search_pane_pct", ["-1", "1", "19", "81", "half"], ["0", "20", "80"]),
    ("search_excerpt_chars", ["49", "2001"], ["50", "2000"]),
    ("search_year_from", ["2101", "x"], ["0", "1789", "2100"]), ("search_year_to", ["2101", ""], ["0", "2100"])])
def test_search_page_settings_have_bounds(signed_in, data_dir, name, bad, ok):
    for value in bad:
        assert post(signed_in, "/settings", **dict(db.DEFAULTS, **{name: value})).status_code == 400, value
    assert _setting(data_dir, name) == db.DEFAULTS[name]
    for value in ok:
        assert post(signed_in, "/settings", **dict(db.DEFAULTS, **{name: value})).status_code == 303, value
        assert _setting(data_dir, name) == value


def test_validate_settings_can_check_only_the_named_ones():
    assert webapp_app._validate_settings({"search_keep": " 40 "}, names={"search_keep"}) == ({"search_keep": "40"}, [])
    values, errors = webapp_app._validate_settings({"search_keep": "0"}, names={"search_keep"})
    assert values == {} and len(errors) == 1 and "from 1 to 5,000" in errors[0]
    # one of a pair that is checked together: no complaint about the missing other half
    assert webapp_app._validate_settings({"max_file_mb": "150"}, names={"max_file_mb"}) == ({"max_file_mb": "150"}, [])
    assert webapp_app._validate_settings({}, names={"search_private_laws"}) == ({"search_private_laws": "0"}, [])


def test_starter_workbook_downloads(signed_in):
    r = signed_in.get("/starter.xlsx")
    assert r.status_code == 200
    assert r.headers["content-disposition"].startswith("attachment;")
    wb = openpyxl.load_workbook(io.BytesIO(r.content))
    assert {"Settings", "Attachments", "Recipients"} <= set(wb.sheetnames)


def test_streamed_body_over_limit_refused(signed_in, tmp_path, data_dir):
    conn = db.connect(db.db_path(data_dir))
    db.set_setting(conn, "max_batch_mb", "1")
    db.set_setting(conn, "max_file_mb", "1")
    conn.close()
    batch_id = new_batch(signed_in, tmp_path)
    csrf = token(signed_in)
    boundary = "b0undary"

    def body():  # no Content-Length: sent chunked
        yield (f"--{boundary}\r\nContent-Disposition: form-data; name=\"csrf\"\r\n\r\n{csrf}\r\n"
               f"--{boundary}\r\nContent-Disposition: form-data; name=\"files\"; "
               f"filename=\"big.bin\"\r\n\r\n").encode()
        for _ in range(3 * 16):
            yield b"x" * (64 * 1024)
        yield f"\r\n--{boundary}--\r\n".encode()

    r = signed_in.post(f"/batches/{batch_id}/files", content=body(),
                       headers={"Content-Type": f"multipart/form-data; boundary={boundary}"})
    assert r.status_code == 413
    assert "big.bin" not in signed_in.get(f"/batches/{batch_id}").text


# --- removing one upload (final review) ----------------------------------------------------

def remove(c, batch_id, path, **extra):
    return c.post(f"/batches/{batch_id}/files/remove", data={"csrf": token(c), "path": path, **extra})


def zipped(**entries):
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w") as zf:
        for name, data in entries.items():
            zf.writestr(name, data)
    return buf.getvalue()


def test_remove_one_upload(signed_in, tmp_path, app):
    batch_id = ready_batch(signed_in, tmp_path)
    assert upload(signed_in, batch_id, ("more.zip", zipped(**{"a/x.txt": b"1"}))).status_code == 303
    page = signed_in.get(f"/batches/{batch_id}").text
    assert page.count('action="/batches/' + batch_id + '/files/remove"') == 3  # one per upload
    files = app.state.site.store.root / batch_id / "files"
    r = remove(signed_in, batch_id, "a/x.txt")
    assert r.status_code == 303 and r.headers["location"] == f"/batches/{batch_id}"
    assert not (files / "a").exists()  # its now-empty folder went too
    assert (files / "t.oft").is_file() and (files / "logo.png").is_file()
    assert remove(signed_in, batch_id, "logo.png").status_code == 303
    assert not (files / "logo.png").exists()
    page = signed_in.get(f"/batches/{batch_id}").text
    assert "logo.png" in page  # still named by the workbook...
    assert "Missing (upload it below)" in page  # ...and now missing


def test_ambiguity_can_be_fixed_by_removing_one(signed_in, tmp_path):
    batch_id = new_batch(signed_in, tmp_path, files=())
    assert upload(signed_in, batch_id, ("both.zip", zipped(**{"a/t.oft": b"1", "b/t.oft": b"2"}))).status_code == 303
    page = html.unescape(signed_in.get(f"/batches/{batch_id}").text)
    assert "Remove one of them" in page and "rename" not in page
    assert remove(signed_in, batch_id, "b/t.oft").status_code == 303
    page = signed_in.get(f"/batches/{batch_id}").text
    assert "Ambiguous" not in page


@pytest.mark.parametrize("path", ["nope.txt", "../batch.json", "/etc/passwd", "a/../t.oft", "./t.oft",
                                  "", "files/t.oft", "T.OFT", "a", ".incoming-x/t.oft"])
def test_remove_only_listed_uploads(signed_in, tmp_path, app, path):
    batch_id = ready_batch(signed_in, tmp_path)
    assert upload(signed_in, batch_id, ("more.zip", zipped(**{"a/x.txt": b"1"}))).status_code == 303
    root = app.state.site.store.root / batch_id
    before = sorted(p.relative_to(root).as_posix() for p in root.rglob("*"))
    r = remove(signed_in, batch_id, path)
    assert r.status_code in (400, 404)
    assert sorted(p.relative_to(root).as_posix() for p in root.rglob("*")) == before


def test_remove_needs_csrf(signed_in, tmp_path, app):
    batch_id = ready_batch(signed_in, tmp_path)
    r = signed_in.post(f"/batches/{batch_id}/files/remove", data={"path": "t.oft"})
    assert r.status_code == 403
    r = signed_in.post(f"/batches/{batch_id}/files/remove", data={"path": "t.oft", "csrf": "x" * 64})
    assert r.status_code == 403
    assert (app.state.site.store.root / batch_id / "files" / "t.oft").is_file()


def test_remove_refused_while_running(signed_in, tmp_path, app):
    batch_id = ready_batch(signed_in, tmp_path)
    started, release = threading.Event(), threading.Event()

    class Slow(AnyTemplateOutlook):
        def read_template(self, path):
            started.set()
            release.wait(5)
            return super().read_template(path)

    app.state.runs._factory = Slow
    assert post(signed_in, f"/batches/{batch_id}/check").status_code == 303
    started.wait(5)
    try:
        assert remove(signed_in, batch_id, "t.oft").status_code == 409
    finally:
        release.set()
    wait(signed_in, batch_id)
    assert (app.state.site.store.root / batch_id / "files" / "t.oft").is_file()


def test_remove_touches_the_batch(signed_in, tmp_path, app, clock):
    batch_id = ready_batch(signed_in, tmp_path)
    clock.advance(hours=3)
    assert remove(signed_in, batch_id, "logo.png").status_code == 303
    info = [b for b in app.state.site.store.list("ann") if b.id == batch_id][0]
    assert info.last_used == clock.now.timestamp()


def test_remove_on_batch_deleted_while_waiting_for_lock_is_404(signed_in, tmp_path, app):
    batch_id = ready_batch(signed_in, tmp_path)
    csrf = token(signed_in)
    site = app.state.site
    real = site.batch_lock

    def lock_after_delete(bid):
        lock = real(bid)
        site.store.delete("ann", bid)
        return lock

    site.batch_lock = lock_after_delete
    r = signed_in.post(f"/batches/{batch_id}/files/remove", data={"csrf": csrf, "path": "t.oft"})
    assert r.status_code == 404
    assert not (site.store.root / batch_id).exists()


def test_progress_script_stops_on_missing_batch():
    # Static check (the JS isn't run in tests): a 404/401 from the status URL ends polling
    # and goes to the batches page instead of polling forever.
    js = (Path(__file__).resolve().parents[1] / "src" / "webapp" / "static" / "progress.js").read_text()
    assert re.search(r"r\.status === 404 \|\| r\.status === 401", js)
    assert 'window.location.assign("/")' in js


# --- font ------------------------------------------------------------------------------

def test_batch_page_has_font_picker_in_the_run_form(signed_in, tmp_path):
    batch_id = ready_batch(signed_in, tmp_path)
    page = signed_in.get(f"/batches/{batch_id}").text
    assert 'name="font"' in page and 'list="font-choices"' in page
    assert '<option value="same as template">' in page and '<option value="Arial">' in page
    assert f'formaction="/batches/{batch_id}/build"' in page


def test_font_chosen_on_page_is_used_and_remembered(signed_in, tmp_path):
    batch_id = ready_batch(signed_in, tmp_path)
    assert post(signed_in, f"/batches/{batch_id}/build", font="  Georgia ").status_code == 303
    status = wait(signed_in, batch_id)
    r = signed_in.get(f"/batches/{batch_id}/zips/{status['zip_name']}")
    with zipfile.ZipFile(io.BytesIO(r.content)) as zf:
        assert 'font-family:"Georgia"' in zf.read("a@x.com.oft").decode()
    assert 'name="font" list="font-choices" value="Georgia"' in signed_in.get(f"/batches/{batch_id}").text


def test_blank_font_uses_workbook_and_leaves_template_alone(signed_in, tmp_path):
    batch_id = ready_batch(signed_in, tmp_path)
    status = build(signed_in, batch_id)
    r = signed_in.get(f"/batches/{batch_id}/zips/{status['zip_name']}")
    with zipfile.ZipFile(io.BytesIO(r.content)) as zf:
        assert "font-family" not in zf.read("a@x.com.oft").decode()


def test_bad_font_refused_before_running(signed_in, tmp_path):
    batch_id = ready_batch(signed_in, tmp_path)
    r = post(signed_in, f"/batches/{batch_id}/check", font='Arial"><script>')
    assert r.status_code == 400
    assert "isn&#39;t a font name" in r.text or "isn't a font name" in r.text
    assert 'Arial"><script>' not in r.text
    assert signed_in.get(f"/batches/{batch_id}/status").json()["state"] == "idle"
