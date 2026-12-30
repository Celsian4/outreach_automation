"""Local mode (the search site on one computer, no sign-in) and its start command."""
import re
import socket

import pytest
from fastapi.testclient import TestClient

from webapp import db, local
from webapp.app import create_app
from webapp.testing import SECRET, csrf_from, new_client


@pytest.fixture
def local_app(tmp_path, small_index, fake_embedder):
    return create_app(tmp_path / "site", secret=SECRET, record_home=small_index,
                      embedder_factory=fake_embedder, local=True)


def client_for(app, host="127.0.0.1:8766", client=("127.0.0.1", 50000)):
    return TestClient(app, base_url=f"http://{host}", follow_redirects=False, client=client)


@pytest.fixture
def local_client(local_app):
    return client_for(local_app)


def search_form(page: str) -> dict:
    """The settings form as a browser would send it back unchanged."""
    form = {}
    for tag in re.findall(r"<input [^>]*>", page):
        name = re.search(r'name="([^"]+)"', tag).group(1)
        if 'type="checkbox"' in tag and " checked" not in tag:
            continue
        form[name] = re.search(r'value="([^"]*)"', tag).group(1)
    for name, options in re.findall(r'<select name="([^"]+)"[^>]*>(.*?)</select>', page, re.S):
        form[name] = re.search(r'<option value="([^"]*)" selected>', options).group(1)
    return form


def fail(*args, **kw):
    raise AssertionError("not expected to be called")


def test_local_mode_needs_no_sign_in(local_client):
    r = local_client.get("/record")
    assert r.status_code == 200 and "Sign out" not in r.text and "Batches" not in r.text
    assert 'href="/settings"' in r.text and "/starter.xlsx" not in r.text
    assert r.headers["content-security-policy"].startswith("default-src 'self'")
    assert r.headers["cache-control"] == "no-store"


def test_local_mode_only_has_search_and_settings(local_client):
    home = local_client.get("/")
    assert home.status_code == 303 and home.headers["location"] == "/record"
    for path in ("/login", "/starter.xlsx", "/batches/x", "/recordx", "/settings/x"):
        assert local_client.get(path).status_code == 404, path
    assert local_client.post("/logout", data={}).status_code == 404
    assert local_client.post("/batches", data={}).status_code == 404
    assert local_client.get("/static/site.css").status_code == 200
    assert local_client.get("/record/results", params={"q": "wool tariff"}).status_code == 200


@pytest.mark.parametrize("client, host", [(("10.0.0.5", 1), "127.0.0.1:8766"), (("127.0.0.1", 1), "evil.example"),
                                         (("127.0.0.1", 1), "192.168.1.20:8766"),
                                         (("127.0.0.1", 1), "127.0.0.1.evil.example:8766"),
                                         (("testclient", 1), "localhost:8766")])
def test_local_mode_refuses_other_addresses(local_app, client, host):
    c = client_for(local_app, host, client)
    r = c.get("/record")
    assert r.status_code == 403 and r.text == "This site only answers on this computer."
    assert c.get("/static/record.css").status_code == 403
    assert c.get("/").status_code == 403


@pytest.mark.parametrize("client, host", [(("127.0.0.1", 1), "localhost:8766"), (("::1", 1), "[::1]:8766"),
                                         (("127.0.0.1", 1), "LOCALHOST"), (("::1", 1), "127.0.0.1:9000")])
def test_local_mode_answers_this_computer_by_any_of_its_names(local_app, client, host):
    assert client_for(local_app, host, client).get("/record").status_code == 200


def test_local_mode_ignores_forwarded_addresses(local_app):
    c = client_for(local_app, client=("10.0.0.5", 1))
    assert c.get("/record", headers={"x-forwarded-for": "127.0.0.1"}).status_code == 403


def test_local_mode_refuses_requests_another_site_makes_in_the_background(local_client):
    background = {"sec-fetch-site": "cross-site", "sec-fetch-mode": "no-cors", "sec-fetch-dest": "image"}
    r = local_client.get("/record/results", params={"q": "wool"}, headers=background)
    assert r.status_code == 403
    followed_link = {"sec-fetch-site": "cross-site", "sec-fetch-mode": "navigate", "sec-fetch-dest": "document"}
    assert local_client.get("/record", headers=followed_link).status_code == 200
    own_page = {"sec-fetch-site": "same-origin", "sec-fetch-mode": "cors"}
    assert local_client.get("/record", headers=own_page).status_code == 200


def test_local_settings_are_the_search_settings_and_save(local_client, tmp_path):
    page = local_client.get("/settings")
    assert page.status_code == 200
    assert "search_keep" in page.text and "lockout_failures" not in page.text and "update_hour" not in page.text
    assert "on the Mac" not in page.text and "Sign out" not in page.text
    form = search_form(page.text)
    assert set(form) - {"csrf"} == {n for n in db.DEFAULTS if n.startswith("search_")} - {"search_private_laws"}
    r = local_client.post("/settings", data={**form, "search_keep": "300", "csrf": csrf_from(page.text)})
    assert r.status_code == 303
    after = local_client.get("/settings").text
    assert 'name="search_keep" type="number" min="1" max="5000" step="1" value="300"' in after
    conn = db.connect(db.db_path(tmp_path / "site"))
    assert db.get_setting(conn, "search_keep") == "300" and db.get_setting(conn, "batch_hours") == "24"
    conn.close()


def test_local_settings_refuse_bad_values_and_a_missing_form_token(local_client):
    page = local_client.get("/settings")
    form = search_form(page.text)
    bad = local_client.post("/settings", data={**form, "search_keep": "0"})
    assert bad.status_code == 400 and "from 1 to 5,000" in bad.text and "lockout_failures" not in bad.text
    assert local_client.post("/settings", data={**form, "csrf": "wrong"}).status_code == 403
    del form["csrf"]
    assert local_client.post("/settings", data=form).status_code == 403


def test_the_form_token_is_new_at_each_start(tmp_path, small_index, fake_embedder):
    def token():
        app = create_app(tmp_path / "site", secret=SECRET, record_home=small_index,
                         embedder_factory=fake_embedder, local=True)
        return csrf_from(client_for(app).get("/settings").text)

    assert token() != token()


def test_server_mode_still_asks_for_sign_in(data_dir, clock, small_index, fake_embedder):
    app = create_app(data_dir, secret=SECRET, clock=clock, record_home=small_index, embedder_factory=fake_embedder)
    c = new_client(app, client=("127.0.0.1", 50000))
    for path in ("/record", "/settings", "/"):
        r = c.get(path)
        assert r.status_code == 303 and r.headers["location"] == "/login", path
    assert c.get("/login").status_code == 200


# ---- the start command ---------------------------------------------------------------------

def test_start_command(tmp_path, capsys):
    served, opened = [], []
    home = tmp_path / "CRECSearch"
    home.mkdir()
    code = local.main(["--index", str(home), "--port", "8799"],
                      serve=lambda app, **kw: served.append(kw), open_browser=opened.append)
    assert code == 0 and served == [{"host": "127.0.0.1", "port": 8799, "log_level": "warning"}]
    assert (tmp_path / "CRECSearch-site").is_dir() and not (home / "site.db").exists()
    assert list(home.iterdir()) == []  # nothing is written in the index folder
    assert opened == ["http://127.0.0.1:8799/record"]
    assert capsys.readouterr().out == "Record search is running at http://127.0.0.1:8799/record (Ctrl-C stops it).\n"


def test_start_command_serves_the_local_site(tmp_path):
    apps = []
    local.main(["--index", str(tmp_path / "CRECSearch"), "--data", str(tmp_path / "elsewhere"), "--no-browser"],
               serve=lambda app, **kw: apps.append(app), open_browser=fail)
    assert (tmp_path / "elsewhere").is_dir() and not (tmp_path / "CRECSearch-site").exists()
    assert not (tmp_path / "CRECSearch").exists()  # a missing index folder is not created either
    c = client_for(apps[0])
    assert c.get("/record").status_code == 200 and c.get("/login").status_code == 404


def test_start_command_defaults(tmp_path, monkeypatch):
    monkeypatch.setenv("HOME", str(tmp_path))
    served = []
    local.main(["--no-browser"], serve=lambda app, **kw: served.append((app, kw)), open_browser=fail)
    assert served[0][1]["port"] == 8766 and (tmp_path / "CRECSearch-site" / "site.db").is_file()
    assert served[0][0].state.record_home == tmp_path / "CRECSearch"


@pytest.mark.parametrize("data", ["site", "."])
def test_start_command_refuses_a_data_folder_inside_the_index(tmp_path, capsys, data):
    code = local.main(["--index", str(tmp_path), "--data", str(tmp_path / data)], serve=fail, open_browser=fail)
    assert code == 2 and "inside the index folder" in capsys.readouterr().err
    assert list(tmp_path.iterdir()) == []


def test_start_command_says_when_the_port_is_taken(tmp_path, capsys):
    with socket.socket() as taken:
        taken.bind(("127.0.0.1", 0))
        taken.listen(1)
        port = taken.getsockname()[1]
        code = local.main(["--index", str(tmp_path / "ix"), "--port", str(port)], serve=fail, open_browser=fail)
    assert code == 1
    assert capsys.readouterr().err == f"Port {port} is in use. Is the site already running? Try --port.\n"


def test_no_browser_flag(tmp_path):
    served = []
    assert local.main(["--index", str(tmp_path / "ix"), "--no-browser"],
                      serve=lambda app, **kw: served.append(kw), open_browser=fail) == 0
    assert len(served) == 1
