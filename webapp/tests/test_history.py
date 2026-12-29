"""Past searches: each person's own list of what they searched for, as links that run it again."""
import re
from html import unescape

import pytest
from fastapi.testclient import TestClient

from webapp import db, history
from webapp.app import create_app
from webapp.cli import main
from webapp.testing import PW, SECRET, csrf_from, globe_unit, signed_in_client, statute_units, wool_unit

ROW = re.compile(r'<li class="past">.*?</li>', re.S)


def search(c, q="wool tariff", **params):
    r = c.get("/record/results", params={"q": q, **params})
    assert r.status_code == 200
    return r


def past(c):
    """The rows of the Past searches page, newest first: (words, link, the rest of the row's text)."""
    r = c.get("/record/history")
    assert r.status_code == 200, r.text
    rows = []
    for row in ROW.findall(r.text):
        link = re.search(r'<a class="again" href="([^"]+)">(.*?)</a>', row, re.S)
        rest = re.sub(r"\s+", " ", re.sub(r"<[^>]+>", " ", row[link.end():])).strip()
        rows.append((unescape(link.group(2)).strip(), unescape(link.group(1)), unescape(rest)))
    return rows


@pytest.fixture
def two(make_app, indexed):
    app = make_app(indexed)
    return signed_in_client(app, "ann"), signed_in_client(app, "bob")


def set_keep(data_dir, keep):
    conn = db.connect(db.db_path(data_dir))
    db.set_setting(conn, "search_history_keep", str(keep))
    conn.close()


def test_a_search_is_listed_once_with_its_words_summary_and_time(rec_both):
    search(rec_both, **{"from": "1860", "to": "1880", "chamber": "senate"})
    (words, link, rest), = past(rec_both)
    assert words == "wool tariff"
    assert link.startswith("/record/results?") and "q=wool+tariff" in link and "from=1860" in link
    assert "All sources, 1860 to 1880, Senate" in rest
    assert re.search(r"Took \d+\.\d s: ", rest)
    assert re.search(r'<time datetime="\d{4}-\d\d-\d\dT\d\d:\d\d:\d\dZ">', rec_both.get("/record/history").text)
    again = rec_both.get(link)                                    # the link runs the same search
    assert again.status_code == 200 and 'id="results-line"' in again.text
    assert len(past(rec_both)) == 1                               # and running it again adds nothing


def test_the_summary_names_what_was_narrowed(rec_both):
    search(rec_both)
    search(rec_both, "seat of a Senator", source="globe")
    search(rec_both, "duties", source=["globe", "statutes"], **{"from": "1850"})
    rows = past(rec_both)
    assert [words for words, _link, _rest in rows] == ["duties", "seat of a Senator", "wool tariff"]   # newest first
    assert "Congressional Globe and Statutes at Large, from 1850" in rows[0][2]
    assert "Congressional Globe, all years" in rows[1][2]
    assert "All sources, all years" in rows[2][2]


def test_reloading_paging_and_changing_tabs_add_nothing(rec_many):
    first = search(rec_many, per="5")
    search(rec_many, per="5")                                                # reload
    search(rec_many, per="5", shown="10")                                    # Show the next 5, as an address
    search(rec_many, per="5", tab="statutes-at-large")                       # another tab
    assert rec_many.get("/record/more", params={"q": "wool tariff", "per": "5", "start": "5"}).status_code == 200
    assert rec_many.get("/record/export.xlsx", params={"q": "wool tariff", "per": "5"}).status_code == 200
    debate = re.search(r'href="(/record/debate/[^"]+)"', first.text).group(1)
    assert rec_many.get(unescape(debate)).status_code == 200
    (words, link, _rest), = past(rec_many)
    assert words == "wool tariff" and "shown=" not in link and "tab=" not in link and "per=5" in link


def test_a_search_that_did_not_run_is_not_listed(rec):
    assert rec.get("/record/results", params={"q": ""}).status_code == 200            # no topic
    assert rec.get("/record/results", params={"q": "wool", "from": "18x0"}).status_code == 400
    assert rec.get("/record").status_code == 200
    assert past(rec) == []
    assert "No past searches yet." in rec.get("/record/history").text


def test_a_search_with_no_index_is_not_listed(rec_empty):
    assert rec_empty.get("/record/results", params={"q": "wool"}).status_code == 200
    assert past(rec_empty) == []


def test_the_same_search_after_another_is_listed_again(rec):
    search(rec, "wool")
    search(rec, "iron")
    search(rec, "wool")
    assert [words for words, _l, _r in past(rec)] == ["wool", "iron", "wool"]


def test_each_person_sees_only_their_own(two):
    ann, bob = two
    search(ann, "wool tariff")
    search(bob, "seat of a Senator")
    assert [w for w, _l, _r in past(ann)] == ["wool tariff"]
    assert [w for w, _l, _r in past(bob)] == ["seat of a Senator"]


def test_clear_empties_only_the_askers_list(two):
    ann, bob = two
    search(ann, "wool tariff")
    search(bob, "seat of a Senator")
    page = ann.get("/record/history").text
    assert 'action="/record/history/clear"' in page
    r = ann.post("/record/history/clear", data={"csrf": csrf_from(page)})
    assert r.status_code == 303 and r.headers["location"] == "/record/history"
    assert past(ann) == [] and [w for w, _l, _r in past(bob)] == ["seat of a Senator"]
    assert 'action="/record/history/clear"' not in ann.get("/record/history").text    # nothing left to clear


def test_clear_needs_the_csrf_token(two):
    ann, _bob = two
    search(ann, "wool tariff")
    assert ann.post("/record/history/clear", data={}).status_code == 403
    assert ann.post("/record/history/clear", data={"csrf": "wrong"}).status_code == 403
    assert ann.get("/record/history/clear").status_code == 405
    assert len(past(ann)) == 1


def test_the_page_needs_a_sign_in(make_app, indexed):
    c = TestClient(make_app(indexed), base_url="https://testserver", follow_redirects=False)
    r = c.get("/record/history")
    assert r.status_code == 303 and r.headers["location"] == "/login"
    assert c.post("/record/history/clear", data={}).status_code in (303, 401, 403)


def test_only_the_newest_are_kept(rec, data_dir):
    set_keep(data_dir, 2)
    for q in ("wool", "iron", "sugar"):
        search(rec, q)
    assert [w for w, _l, _r in past(rec)] == ["sugar", "iron"]


def test_keep_of_zero_records_nothing_and_says_so(rec, data_dir):
    search(rec, "wool")
    set_keep(data_dir, 0)
    search(rec, "iron")
    assert [w for w, _l, _r in past(rec)] == ["wool"]             # what was already there stays until cleared
    assert "Past searches are turned off in Settings." in rec.get("/record/history").text


def test_the_words_are_shown_as_text(rec):
    search(rec, '<b>wool</b> "tariff" & duties')
    (words, link, _rest), = past(rec)
    assert words == '<b>wool</b> "tariff" & duties'
    assert "<b>wool</b>" not in rec.get("/record/history").text
    assert rec.get(link).status_code == 200


def test_the_page_keeps_to_the_search_site_look(rec):
    search(rec, "wool")
    html = rec.get("/record/history").text
    assert '<link rel="stylesheet" href="/static/record.css">' in html and "<h1>Past searches</h1>" in html
    assert not re.search(r"\sstyle\s*=", html) and not re.search(r"<script(?![^>]*\ssrc=)", html)


def test_in_local_mode_the_list_belongs_to_local(tmp_path, small_index, fake_embedder):
    app = create_app(tmp_path / "site", secret=SECRET, record_home=small_index, embedder_factory=fake_embedder,
                     local=True)
    c = TestClient(app, base_url="http://127.0.0.1:8766", follow_redirects=False, client=("127.0.0.1", 50000))
    search(c, "wool tariff")
    assert [w for w, _l, _r in past(c)] == ["wool tariff"]
    conn = db.connect(db.db_path(tmp_path / "site"))
    assert [r["username"] for r in conn.execute("SELECT username FROM searches")] == ["local"]
    conn.close()
    page = c.get("/record/history").text
    assert c.post("/record/history/clear", data={"csrf": csrf_from(page)}).status_code == 303
    assert past(c) == []


STEPS = re.compile(r"Took \d+\.\d s: (reading your words \d+\.\d s, meaning \d+\.\d s, looking up matches \d+\.\d s, )?"
                   r"(exact words \d+\.\d s, )?ranking \d+\.\d s, opening results \d+\.\d s\.")


def test_a_past_search_keeps_how_long_each_step_took(rec_both):
    shown = search(rec_both).text
    line = STEPS.search(unescape(re.sub(r"<[^>]+>", "", shown))).group(0)          # as the results page said it
    assert "reading your words" in line and "exact words" in line
    (_words, _link, rest), = past(rec_both)
    assert line in rest and "took" not in rest                                      # the same line, not a bare total
    search(rec_both, "duties", mix="0")                                             # exact words only: fewer steps
    rest = past(rec_both)[0][2]
    assert STEPS.search(rest) and "meaning" not in rest and "exact words" in rest


def test_a_search_answered_from_a_kept_list_says_so_in_the_list(rec):
    search(rec)
    search(rec, "duties")
    search(rec)                                                                     # ranked earlier: the list was kept
    rows = past(rec)
    assert [words for words, _link, _rest in rows] == ["wool tariff", "duties", "wool tariff"]
    assert re.search(r"Took \d+\.\d s, from the ranked list kept for this search\.", rows[0][2])
    assert STEPS.search(rows[2][2])


def test_a_list_from_before_step_times_were_kept_still_shows(tmp_path):
    path = tmp_path / "site.db"
    import sqlite3
    old = sqlite3.connect(path)
    old.executescript("""CREATE TABLE searches (id INTEGER PRIMARY KEY AUTOINCREMENT, username TEXT NOT NULL,
        at REAL NOT NULL, query TEXT NOT NULL, params TEXT NOT NULL, summary TEXT NOT NULL, took_ms INTEGER NOT NULL);
        INSERT INTO searches(username, at, query, params, summary, took_ms)
        VALUES('ann', 10.0, 'wool', 'q=wool', 'All sources, all years', 1234);""")
    old.close()
    conn = db.connect(path)                                                         # opening it adds the column
    try:
        (row,) = history.recent(conn, "ann")
        assert row["steps"] == "" and row["took_ms"] == 1234
        assert history.record(conn, "ann", at=11.0, query="silk", params="q=silk", summary="s", took_ms=5,
                              steps="Took 0.0 s: ranking 0.0 s.", keep=5)
        assert [r["steps"] for r in history.recent(conn, "ann")] == ["Took 0.0 s: ranking 0.0 s.", ""]
    finally:
        conn.close()
    db.connect(path).close()                                                        # and opening it again is harmless


def test_an_old_entry_without_step_times_shows_its_total(rec, data_dir):
    conn = db.connect(db.db_path(data_dir))
    conn.execute("INSERT INTO searches(username, at, query, params, summary, took_ms) "
                 "VALUES('ann', 10.0, 'wool', 'q=wool', 'All sources, all years', 1234)")
    conn.close()
    (_words, _link, rest), = past(rec)
    assert "took 1.2 s" in rest


def test_record_recent_and_clear(conn):
    kw = dict(summary="All sources, all years", took_ms=1200, keep=3)
    assert history.record(conn, "ann", at=1.0, query="wool", params="q=wool", **kw) is True
    assert history.record(conn, "ann", at=2.0, query="wool", params="q=wool", **kw) is False     # the newest again
    assert history.record(conn, "bob", at=3.0, query="wool", params="q=wool", **kw) is True      # bob's own list
    for n, q in enumerate(("iron", "sugar", "salt"), 4):
        assert history.record(conn, "ann", at=float(n), query=q, params=f"q={q}", **kw) is True
    rows = history.recent(conn, "ann")
    assert [r["query"] for r in rows] == ["salt", "sugar", "iron"]                               # keep=3, oldest gone
    assert rows[0]["at"] == 6.0 and rows[0]["took_ms"] == 1200 and rows[0]["summary"] == "All sources, all years"
    assert history.record(conn, "ann", at=9.0, query="tea", params="q=tea", summary="s", took_ms=1, keep=0) is False
    assert len(history.recent(conn, "ann")) == 3
    assert history.clear(conn, "ann") == 3 and history.recent(conn, "ann") == []
    assert [r["query"] for r in history.recent(conn, "bob")] == ["wool"]
    assert history.clear(conn, "nobody") == 0


def test_remove_user_forgets_their_past_searches(tmp_path, capsys, secret, monkeypatch):
    monkeypatch.setattr("webapp.cli.getpass.getpass", lambda prompt="": PW)
    main(["--data", str(tmp_path), "add-user", "ann", "--no-totp"])
    main(["--data", str(tmp_path), "add-user", "bob", "--no-totp"])
    conn = db.connect(db.db_path(tmp_path))
    for user, q in (("ann", "wool"), ("ann", "iron"), ("bob", "sugar")):
        history.record(conn, user, at=1.0, query=q, params=f"q={q}", summary="s", took_ms=1, keep=10)
    capsys.readouterr()
    assert main(["--data", str(tmp_path), "remove-user", "Ann"]) == 0
    assert "2 past search" in capsys.readouterr().out
    assert history.recent(conn, "ann") == [] and len(history.recent(conn, "bob")) == 1
    conn.close()
