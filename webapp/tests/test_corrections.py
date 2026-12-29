"""Correcting misread text on the search site: permission, saving, the index, undo, the list."""
import threading

import pytest

from crecsearch.index import Index
from webapp import auth, corrections, db
from webapp.app import create_app
from webapp.cli import main as cli
from webapp.testing import (PANE_PAGE, SECRET, AnyTemplateOutlook, add_units, csrf_from, fake_embedder_factory, new_client,
                            pane_pdf, pane_units, signed_in_client)

TEXT = PANE_PAGE.replace("\n", " ")


def allow(data_dir, name="ann", on=True):
    conn = db.connect(db.db_path(data_dir))
    auth.set_correct(conn, name, on)
    conn.close()


@pytest.fixture
def app(data_dir, clock, record_home):
    add_units(record_home, pane_units())
    return create_app(data_dir, secret=SECRET, adapter_factory=AnyTemplateOutlook, clock=clock, record_home=record_home,
                      embedder_factory=fake_embedder_factory, page_download=pane_pdf, page_fetch=lambda url: b"")


@pytest.fixture
def ann(app, data_dir):
    allow(data_dir)
    return signed_in_client(app)


def pane(c, passage="rec-passage", q="wool"):
    r = c.get("/record/pane", params={"p": passage, "q": q})
    assert r.status_code == 200
    return r.json()


def save(c, text, passage="rec-passage", **changes):
    ask = pane(c, passage)["correct"]
    return c.post("/record/correct", data={"p": passage, "base": ask["base"], "csrf": ask["csrf"], "text": text, **changes})


def stored(home, passage="rec-passage"):
    with Index(home, readonly=True) as ix:
        return ix.passage(passage).text


def test_a_correction_is_searchable_at_once(ann, record_home):
    assert "<mark>zebra" not in ann.get("/record/results?q=zebra&mix=0").text
    r = save(ann, TEXT.replace("growers", "zebra growers"))
    assert r.status_code == 200 and r.json() == {"message": corrections.SAVED, "applied": True, "passages": ["rec-passage"]}
    page = ann.get("/record/results?q=zebra&mix=0").text
    assert "<mark>zebra</mark>" in page and "Corrected by ann, Dec. 3, 2026" in page
    assert "zebra growers" in stored(record_home)


def test_the_pane_says_who_corrected_it_and_still_finds_it_on_the_page(ann):
    first = pane(ann)
    assert first["corrected"] is None and first["correct"]["text"] == TEXT
    many = " ".join(w + "x" if i % 2 else w for i, w in enumerate(TEXT.split()))
    assert save(ann, many).status_code == 200
    now = pane(ann)
    assert now["corrected"] == "Corrected by ann, Dec. 3, 2026" and now["correct"]["text"] == many
    assert now["correct"]["base"] != first["correct"]["base"]
    assert now["bands"] == first["bands"]                 # placed by the words the PDF has too


def test_the_whole_debate_says_so_too(ann):
    save(ann, TEXT + " Added.")
    page = ann.get("/record/debate/REC-d0").text
    assert "Added." in page and page.count("Corrected by ann") == 1


def test_an_account_without_the_permission_cannot(app, ann, record_home, data_dir):
    base = pane(ann)["correct"]["base"]
    bob = signed_in_client(app, "bob")
    assert pane(bob)["correct"] is None
    token = csrf_from(bob.get("/").text)
    r = bob.post("/record/correct", data={"p": "rec-passage", "base": base, "csrf": token, "text": "nonsense"})
    assert r.status_code == 403 and r.json()["message"] == corrections.NOT_ALLOWED
    assert save(ann, TEXT + " Added.").status_code == 200
    page = bob.get("/record/corrections").text
    assert "Added." in page and "Undo</button>" not in page
    r = bob.post("/record/corrections/undo", data={"csrf": token, "number": "1"})
    assert r.status_code == 403 and "Added." in stored(record_home)
    allow(data_dir, on=False)                             # taken away: from the next request on
    assert pane(ann)["correct"] is None


def test_nobody_signed_in_cannot(app):
    r = new_client(app).post("/record/correct", data={"p": "rec-passage", "text": "x"})
    assert r.status_code == 303 and r.headers["location"] == "/login"


def test_a_save_needs_the_form_token(ann, record_home):
    assert save(ann, "x", csrf="wrong").status_code == 403
    assert stored(record_home) == TEXT


def test_the_statutes_are_not_offered_and_not_accepted(ann, record_home):
    assert pane(ann, "stat-passage")["correct"] is None
    ask = pane(ann)["correct"]
    r = ann.post("/record/correct", data={"p": "stat-passage", "base": ask["base"], "csrf": ask["csrf"], "text": "x"})
    assert r.status_code == 409 and "scan" in r.json()["message"]


def test_refusals_say_why(ann):
    assert save(ann, TEXT).json()["message"] == "Nothing was changed."
    assert save(ann, "  ").json()["message"] == "The corrected text is empty."
    old = pane(ann)["correct"]["base"]
    save(ann, TEXT + " One.")
    r = save(ann, TEXT + " Two.", base=old)
    assert r.status_code == 409 and "while you were editing" in r.json()["message"]
    assert save(ann, "x", p="no-such").status_code == 404
    assert save(ann, "y" * 20_001).status_code == 409


def test_a_long_text_fits_the_form(ann):
    assert save(ann, "\u00e9 " * 9_999 + "x").status_code == 200  # 6 bytes a letter, as a form sends it


def test_undo_and_the_list(ann, record_home):
    save(ann, TEXT.replace("growers", "<i>zebra</i>"))
    page = ann.get("/record/corrections").text
    assert "<del>growers </del><ins>&lt;i&gt;zebra&lt;/i&gt; </ins>" in page and "3 Cong. Rec. 5 (1875)" in page
    r = ann.post("/record/corrections/undo", data={"csrf": csrf_from(page), "number": "1"})
    assert r.status_code == 303 and stored(record_home) == TEXT
    page = ann.get("/record/corrections").text
    assert "Undone by ann" in page and "Undo</button>" not in page
    assert pane(ann)["corrected"] is None
    r = ann.post("/record/corrections/undo", data={"csrf": csrf_from(page), "number": "1"})
    assert r.status_code == 409 and "already undone" in r.text


def test_an_empty_list_and_odd_page_numbers(ann):
    assert "No corrections yet" in ann.get("/record/corrections").text
    for page in ("0", "x", "-1", "99999999999", "\u0662"):
        assert ann.get("/record/corrections", params={"page": page}).status_code == 200


def test_while_the_index_is_busy_it_waits_and_reads_right_already(ann, app, record_home, monkeypatch):
    monkeypatch.setattr(corrections, "RETRY_SECONDS", 0.05)
    with Index(record_home):
        r = save(ann, TEXT + " Added.").json()
        assert r["applied"] is False and "will be added" in r["message"]
        now = pane(ann)
        assert now["text"].endswith("Added.") and corrections.WAITING in now["corrected"]
        assert corrections.WAITING in ann.get("/record/corrections").text
        assert "Added." in ann.get("/record/debate/REC-d0").text
    done = threading.Event()
    for _ in range(200):
        if stored(record_home).endswith("Added."):
            break
        done.wait(0.05)
    assert stored(record_home).endswith("Added.")


def test_a_different_reading_after_a_rebuild_is_listed(ann, record_home, app):
    save(ann, TEXT + " Added.")
    import shutil
    from dataclasses import replace
    shutil.rmtree(record_home)
    unit, [(d, passages)] = pane_units()[0]
    add_units(record_home, [(unit, [(d, [replace(p, text="Read anew") for p in passages])])])
    assert app.state.corrections.apply().left == ("rec-passage",)
    assert corrections.LEFT in ann.get("/record/corrections").text and stored(record_home) == "Read anew"


def test_on_one_s_own_computer_there_is_no_permission_to_give(tmp_path, record_home, clock):
    add_units(record_home, pane_units())
    app = create_app(tmp_path / "site", secret=SECRET, record_home=record_home, embedder_factory=fake_embedder_factory,
                     local=True, clock=clock, page_download=pane_pdf)
    c = new_client(app, client=("127.0.0.1", 5000))
    c.base_url = "http://127.0.0.1:8766"
    assert save(c, TEXT + " Added.").status_code == 200
    assert pane(c)["corrected"] == "Corrected by Carter, Dec. 3, 2026"
    assert (tmp_path / "site" / "corrections.db").is_file()
    assert not list(record_home.glob("*corrections*"))


def test_the_site_puts_corrections_back_when_it_starts(tmp_path, record_home, clock, monkeypatch):
    monkeypatch.setattr(corrections, "RETRY_SECONDS", 0.05)
    add_units(record_home, pane_units())
    kw = dict(secret=SECRET, embedder_factory=fake_embedder_factory, local=True, clock=clock, page_download=pane_pdf)
    c = new_client(create_app(tmp_path / "site", record_home=record_home, **kw), client=("127.0.0.1", 5000))
    c.base_url = "http://127.0.0.1:8766"
    save(c, TEXT + " Added.")
    add_units(tmp_path / "rebuilt", pane_units())
    create_app(tmp_path / "site", record_home=tmp_path / "rebuilt", warm=True, **kw)
    for _ in range(200):
        if stored(tmp_path / "rebuilt").endswith("Added."):
            break
        threading.Event().wait(0.05)
    assert stored(tmp_path / "rebuilt").endswith("Added.")


def test_the_command_that_gives_and_takes_the_permission(data_dir, secret, capsys):
    def run(*args):
        code = cli(["--data", str(data_dir), *args])
        return code, capsys.readouterr()

    assert run("list-users")[1].out == "ann\nbob\n"
    assert run("set-correct", "Bob", "on")[0] == 0
    assert run("list-users")[1].out == "ann\nbob (may correct text)\n"
    assert run("set-correct", "bob", "off")[0] == 0 and run("list-users")[1].out == "ann\nbob\n"
    assert run("set-correct", "nobody", "on")[0] == 1


def test_accounts_from_before_get_the_column_switched_off(tmp_path):
    import sqlite3
    old = sqlite3.connect(tmp_path / "site.db")
    old.execute("CREATE TABLE users (username TEXT PRIMARY KEY, password_hash TEXT NOT NULL, totp_secret TEXT, "
                "last_totp_step INTEGER NOT NULL DEFAULT -1, failed_count INTEGER NOT NULL DEFAULT 0, "
                "locked_until REAL NOT NULL DEFAULT 0)")
    old.execute("INSERT INTO users(username, password_hash) VALUES ('ann', 'x')")
    old.commit()
    old.close()
    conn = db.connect(tmp_path / "site.db")
    assert not auth.may_correct(conn, "ann") and not auth.may_correct(conn, "nobody") and not auth.may_correct(conn, None)
    auth.set_correct(conn, "ann", True)
    assert auth.may_correct(conn, "ann")
    conn.close()


@pytest.mark.parametrize("name,ok", [("Dana", True), ("", False), ("x" * 61, False), ("a\x07b", False)])
def test_the_name_setting(ann, data_dir, name, ok):
    form = dict(db.DEFAULTS, search_corrector_name=name, csrf=csrf_from(ann.get("/settings").text))
    assert ann.post("/settings", data=form).status_code == (303 if ok else 400)


def test_a_correction_does_not_count_the_whole_index_again(ann, record_home, monkeypatch):
    ann.get("/record/results?q=wool")                      # counts what the index holds, then reads the passage table
    ann.get("/record/results?q=growers")                   # ties the two (the warm-up does this in one go)
    counted, count = [], Index.coverage
    monkeypatch.setattr(Index, "coverage", lambda self: counted.append(1) or count(self))
    save(ann, TEXT.replace("growers", "zebra growers"))
    assert ann.get("/record/corrections").status_code == 200
    assert "<mark>zebra</mark>" in ann.get("/record/results?q=zebra&mix=0").text
    assert counted == []
    with Index(record_home) as ix:
        ix.conn.execute("UPDATE units SET title = title || '.'")      # any other change: counted afresh
    ann.get("/record/results?q=wool")
    assert counted


def test_after_the_warm_up_the_first_correction_counts_nothing_again(data_dir, clock, record_home, monkeypatch):
    add_units(record_home, pane_units())
    with Index(record_home) as ix:
        ix.conn.execute("DROP TABLE retexting")            # an index made before corrections were
    app = create_app(data_dir, secret=SECRET, clock=clock, record_home=record_home, local=True, warm=True,
                     embedder_factory=fake_embedder_factory, page_download=pane_pdf)
    app.state.record.warm_thread.join(30)
    c = new_client(app, client=("127.0.0.1", 5000))
    c.base_url = "http://127.0.0.1:8766"
    counted = []
    monkeypatch.setattr(Index, "coverage", lambda self: counted.append(1) or {})
    assert save(c, TEXT.replace("growers", "zebra growers")).json()["applied"]
    assert c.get("/record/corrections").status_code == 200
    assert counted == []


def test_a_corrected_phrase_is_found_in_quotes_and_the_misread_one_is_not(ann):
    text = pane(ann, "rec-other")["correct"]["text"]
    assert "<mark>public documents</mark>" in ann.get("/record/results", params={"q": '"public documents"'}).text
    assert save(ann, text.replace("public documents", "public zebras"), "rec-other").json()["applied"]
    assert "<mark>public zebras</mark>" in ann.get("/record/results", params={"q": '"public zebras"'}).text
    assert "<mark>" not in ann.get("/record/results", params={"q": '"public documents"'}).text
