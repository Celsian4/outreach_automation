"""Compare settings: one search ranked under two sets of settings, side by side, and a button
that makes one side the site's settings."""
import html
import re

import pytest
from fastapi.testclient import TestClient

from webapp import db
from webapp import search as ws
from webapp.app import create_app
from webapp.search import MODEL_UNAVAILABLE, NOT_INDEXED
from webapp.testing import SECRET, csrf_from, many_units, off_topic_units, signed_in_client

SIDE = re.compile(r'<section class="column" id="side-([ab])".*?</section>', re.S)
ROW = re.compile(r'<li class="row[^"]*">.*?</li>', re.S)


def compare(c, q="wool tariff", **params):
    return c.get("/record/compare", params={"q": q, **params})


def text_of(fragment):
    return html.unescape(re.sub(r"\s+", " ", re.sub(r"<[^>]+>", " ", fragment))).strip()


def sides(page):
    """{"a": [row text, ...], "b": [...]} as the page lists them."""
    return {side.group(1): [text_of(row) for row in ROW.findall(side.group(0))] for side in SIDE.finditer(page)}


def column(page, side):
    return next(m.group(0) for m in SIDE.finditer(page) if m.group(1) == side)


def same_line(page):
    return text_of(re.search(r'<p class="same"[^>]*>(.*?)</p>', page, re.S).group(1))


def field(page, name):
    return re.search(rf'<input[^>]*name="{name}"[^>]*value="([^"]*)"', page).group(1)


def settings_now(data_dir):
    conn = db.connect(db.db_path(data_dir))
    try:
        return {name: db.get_setting(conn, name) for name in
                ("search_match_threshold_pct", "search_meaning_pct", "search_focus_pct", "search_candidates")}
    finally:
        conn.close()


@pytest.fixture
def mixed(site_for):
    """Four debates on the wool tariff and three that share none of its words."""
    return site_for([*many_units(4), *off_topic_units()])


def test_equal_settings_give_the_same_lists(rec_many):
    r = compare(rec_many, a_cut="60", b_cut="60")
    assert r.status_code == 200
    assert same_line(r.text) == "10 of the top 10 are the same, 25 of the top 25."
    both = sides(r.text)
    assert len(both["a"]) == len(both["b"]) == 25
    for n, (left, right) in enumerate(zip(both["a"], both["b"]), 1):
        assert left.startswith(f"{n}.") and left == right
        assert f"also no. {n} in the other list" in left
    assert "only in this list" not in r.text


def test_a_row_shows_place_heading_date_and_citation(rec_many):
    row = sides(compare(rec_many, a_cut="60", b_cut="60").text)["a"][0]
    assert re.match(r"1\. HEADING 0 OF M\d\d ", row)
    assert re.search(r"Jan\. \d+, 1880|Feb\. \d+, 1880", row)
    assert "166 Cong. Rec. S1 (daily ed. Mar. 4, 2020)" in row               # the best passage's citation, as stored
    assert 'href="/record/debate/' in column(compare(rec_many).text, "a")


def test_a_short_list_counts_what_there_is(mixed):
    r = compare(mixed, a_mix="0", b_mix="0", a_cut="1", b_cut="1")
    assert same_line(r.text) == "4 of the top 4 are the same."


def test_exact_words_against_meaning_disagree(mixed):
    r = compare(mixed, a_mix="0", b_mix="100", a_cut="1", b_cut="1")
    assert r.status_code == 200
    both = sides(r.text)
    assert len(both["a"]) == 4 and len(both["b"]) == 7
    assert same_line(r.text) == "4 of the top 7 are the same."
    assert all("in the other list" in row for row in both["a"])
    assert [("only in this list" in row) for row in both["b"]] == [False] * 4 + [True] * 3
    assert 'class="row only"' in column(r.text, "b") and 'class="row only"' not in column(r.text, "a")


def test_each_side_shows_its_own_steps_and_how_much_matched(mixed):
    r = compare(mixed, a_mix="0", b_mix="100", a_cut="1", b_cut="1")
    a, b = text_of(column(r.text, "a")), text_of(column(r.text, "b"))
    assert re.search(r"Took \d+\.\d s: exact words \d+\.\d s, ranking", a) and "meaning" not in a.split("Took")[1].split(".")[0]
    assert re.search(r"Took \d+\.\d s: reading your words \d+\.\d s, meaning \d+\.\d s", b) and "exact words" not in b
    assert "4 matched" in a and "7 matched" in b


def test_left_blank_a_is_the_current_settings_and_b_the_same_with_cutoff_90(rec_many, data_dir):
    conn = db.connect(db.db_path(data_dir))
    for name, value in (("search_meaning_pct", "55"), ("search_focus_pct", "35"), ("search_candidates", "300"),
                        ("search_match_threshold_pct", "45")):
        db.set_setting(conn, name, value)
    conn.close()
    page = compare(rec_many).text
    assert [field(page, f"a_{n}") for n in ("cut", "mix", "focus", "cand")] == ["45", "55", "35", "300"]
    assert [field(page, f"b_{n}") for n in ("cut", "mix", "focus", "cand")] == ["90", "55", "35", "300"]
    page = compare(rec_many, a_cut="", b_mix="20").text                       # a blank box is a box left blank
    assert field(page, "a_cut") == "45" and field(page, "b_mix") == "20" and field(page, "b_cut") == "90"


def test_no_topic_shows_the_form_only(rec_many):
    r = rec_many.get("/record/compare")
    assert r.status_code == 200 and 'name="a_cut"' in r.text and 'name="q"' in r.text
    assert sides(r.text) == {} and 'class="same"' not in r.text


@pytest.mark.parametrize("params, message", [
    ({"a_cut": "abc"}, "Side A: the match cutoff must be a whole number from 0 to 100."),
    ({"b_cut": "101"}, "Side B: the match cutoff must be a whole number from 0 to 100."),
    ({"a_mix": "-1"}, "Side A: the weight on meaning must be a whole number from 0 to 100."),
    ({"b_focus": "50.5"}, "Side B: the weight on the best passage must be a whole number from 0 to 100."),
    ({"a_run": "0"}, "Side A: the number of neighboring passages must be a whole number from 1 to 10."),
    ({"b_run": "11"}, "Side B: the number of neighboring passages must be a whole number from 1 to 10."),
    ({"b_runw": "101"}, "Side B: the weight on neighboring passages must be a whole number from 0 to 100."),
    ({"a_cand": "0"}, "Side A: the passages considered must be a whole number from 1 to 10,000."),
    ({"b_cand": "10001"}, "Side B: the passages considered must be a whole number from 1 to 10,000."),
])
def test_a_bad_number_is_refused_and_nothing_is_ranked(rec_many, monkeypatch, params, message):
    def boom(*a, **k):
        raise AssertionError("ranked")

    monkeypatch.setattr(ws.search_mod, "rank", boom)
    r = compare(rec_many, **params)
    assert r.status_code == 400 and message in html.unescape(r.text)
    assert sides(r.text) == {}
    name, value = next(iter(params.items()))
    assert field(r.text, name) == value                                      # what was typed is still in its box


def test_the_lists_are_never_kept_and_the_search_is_not_remembered(make_app, indexed):
    app = make_app(indexed)
    c = signed_in_client(app)
    assert compare(c).status_code == 200
    assert len(app.state.record.kept) == 0
    assert "No past searches yet." in c.get("/record/history").text


def test_tabs_choose_which_list_is_compared(rec_both):
    page = compare(rec_both, a_cut="1", b_cut="1").text
    assert {re.search(r"OF (\w+)", row).group(1) for row in sides(page)["a"]} == {"G1", "U1"}        # the debates
    link = html.unescape(re.search(r'<a[^>]*href="(/record/compare\?[^"]*tab=statutes-at-large[^"]*)"', page).group(1))
    assert "a_cut=1" in link and "b_cut=1" in link and "q=wool+tariff" in link
    statutes = rec_both.get(link).text
    assert sorted(re.search(r"OF (\w+)", row).group(1) for row in sides(statutes)["a"]) == ["S1"]     # public laws


def test_the_filters_of_the_search_carry_over(rec_both):
    page = compare(rec_both, source="globe", a_cut="1", b_cut="1").text
    assert [re.search(r"OF (\w+)", row).group(1) for row in sides(page)["a"]] == ["G1"]
    assert '<input type="hidden" name="source" value="globe">' in page       # and stay when Compare is pressed


def test_a_chamber_the_debates_do_not_have_is_not_ranked_on_either_side(rec_both, count_ranks):
    page = compare(rec_both, chamber="extensions", tab="debates").text
    assert sides(page) == {"a": [], "b": []} and count_ranks() == 0
    assert len(sides(compare(rec_both, chamber="house", tab="debates").text)["a"]) == 1 and count_ranks() == 2


def test_no_index_says_so(rec_empty):
    r = compare(rec_empty)
    assert r.status_code == 200 and NOT_INDEXED in html.unescape(r.text) and sides(r.text) == {}


def test_model_trouble_says_so_and_exact_words_still_compare(make_app, indexed):
    def factory(model, dims, **kw):
        raise RuntimeError("model missing")

    c = signed_in_client(make_app(indexed, factory))
    r = compare(c)
    assert r.status_code == 503 and MODEL_UNAVAILABLE in html.unescape(r.text) and sides(r.text) == {}
    r = compare(c, a_mix="0", b_mix="0")
    assert r.status_code == 200 and sides(r.text)["a"]


def test_the_page_needs_a_sign_in(make_app, indexed):
    c = TestClient(make_app(indexed), base_url="https://testserver", follow_redirects=False)
    r = c.get("/record/compare", params={"q": "wool"})
    assert r.status_code == 303 and r.headers["location"] == "/login"
    assert c.post("/record/compare/save", data={"side": "a"}).status_code in (303, 401, 403)


def test_the_page_keeps_to_the_search_site_look(rec_many):
    page = compare(rec_many).text
    assert '<link rel="stylesheet" href="/static/record.css">' in page and "<h1>Compare settings</h1>" in page
    assert not re.search(r"\sstyle\s*=", page) and not re.search(r"<script(?![^>]*\ssrc=)", page)
    for name in ("a_cut", "a_mix", "a_focus", "a_cand", "b_cut", "b_mix", "b_focus", "b_cand"):
        assert re.search(rf'<input[^>]*name="{name}"[^>]*type="number"|<input[^>]*type="number"[^>]*name="{name}"', page)


# ---- saving one side as the site's settings --------------------------------------------------

def save_form(page, side):
    form = re.search(rf'<form method="post" action="/record/compare/save"[^>]*id="save-{side}".*?</form>', page, re.S).group(0)
    return {m.group(1): html.unescape(m.group(2)) for m in re.finditer(r'<input type="hidden" name="([^"]+)" value="([^"]*)"', form)}


def test_saving_side_b_makes_it_the_sites_settings(rec_many, data_dir):
    page = compare(rec_many, b_cut="90", b_mix="40", b_focus="30", b_cand="200").text
    form = save_form(page, "b")
    assert form["side"] == "b" and form["cut"] == "90" and form["cand"] == "200"
    r = rec_many.post("/record/compare/save", data=form)
    assert r.status_code == 303
    back = r.headers["location"]
    assert back.startswith("/record/compare?") and "saved=b" in back and "b_cut=90" in back and "q=wool+tariff" in back
    assert settings_now(data_dir) == {"search_match_threshold_pct": "90", "search_meaning_pct": "40",
                                      "search_focus_pct": "30", "search_candidates": "200"}
    after = rec_many.get(back)
    assert after.status_code == 200 and "Saved. Searches now use side B's settings." in html.unescape(after.text)
    settings = rec_many.get("/settings").text
    for name, value in (("search_match_threshold_pct", "90"), ("search_meaning_pct", "40"),
                        ("search_focus_pct", "30"), ("search_candidates", "200")):
        assert re.search(rf'name="{name}"[^>]*value="{value}"', settings)
    conn = db.connect(db.db_path(data_dir))
    events = [row[0] for row in conn.execute("SELECT event FROM audit")]
    conn.close()
    changed = next(e for e in events if e.startswith("settings changed by ann: "))
    assert set(changed.split(": ")[1].split(", ")) == {"search_match_threshold_pct", "search_meaning_pct",
                                                        "search_focus_pct", "search_candidates"}


def test_neighbors_together_on_one_side_reach_the_ranking_and_can_be_saved(rec_many, data_dir, monkeypatch):
    asked = []
    real = ws.search_mod.rank
    monkeypatch.setattr(ws.search_mod, "rank", lambda *a, settings, **kw: asked.append(settings) or real(*a, settings=settings, **kw))
    page = compare(rec_many, b_cut="60", b_run="3", b_runw="40").text
    assert [(s.run_length, s.run_weight_pct) for s in asked] == [(1, 50), (3, 40)]
    assert "3 neighbors together weighted 40" in text_of(column(page, "b"))
    assert "neighbors" not in text_of(column(page, "a"))
    assert rec_many.post("/record/compare/save", data=save_form(page, "b")).status_code == 303
    conn = db.connect(db.db_path(data_dir))
    assert db.get_setting(conn, "search_run_length") == "3" and db.get_setting(conn, "search_run_weight_pct") == "40"
    conn.close()


def test_saving_leaves_every_other_setting_alone(rec_many, data_dir):
    conn = db.connect(db.db_path(data_dir))
    db.set_setting(conn, "search_results", "50")
    conn.close()
    form = save_form(compare(rec_many, a_cut="75").text, "a")
    assert rec_many.post("/record/compare/save", data=form).status_code == 303
    conn = db.connect(db.db_path(data_dir))
    assert db.get_setting(conn, "search_results") == "50" and db.get_setting(conn, "search_match_threshold_pct") == "75"
    assert db.get_setting(conn, "session_hours") == db.DEFAULTS["session_hours"]
    conn.close()


def test_saving_needs_the_csrf_token(rec_many, data_dir):
    before = settings_now(data_dir)
    form = save_form(compare(rec_many, b_cut="90").text, "b")
    assert rec_many.post("/record/compare/save", data={**form, "csrf": "wrong"}).status_code == 403
    assert rec_many.post("/record/compare/save", data={k: v for k, v in form.items() if k != "csrf"}).status_code == 403
    assert rec_many.get("/record/compare/save").status_code == 405
    assert settings_now(data_dir) == before


@pytest.mark.parametrize("change", [{"cut": "0"}, {"cut": "abc"}, {"mix": "101"}, {"cand": "0"}, {"side": "c"},
                                    {"focus": ""}])
def test_saving_refuses_values_the_settings_page_would(rec_many, data_dir, change):
    before = settings_now(data_dir)
    form = {**save_form(compare(rec_many, b_cut="90").text, "b"), **change}
    r = rec_many.post("/record/compare/save", data=form)
    assert r.status_code == 400 and "Nothing was saved" in html.unescape(r.text)
    assert settings_now(data_dir) == before


@pytest.mark.parametrize("back", ["//evil.example/x", "https://evil.example/?q=1", "q=wool&next=https://evil.example",
                                  "\r\nLocation: https://evil.example"])
def test_saving_only_ever_returns_to_the_comparison(rec_many, back):
    form = {**save_form(compare(rec_many, b_cut="90").text, "b"), "back": back}
    r = rec_many.post("/record/compare/save", data=form)
    assert r.status_code == 303
    assert r.headers["location"].startswith("/record/compare?") and "evil" not in r.headers["location"].split("?")[0]
    assert "next=" not in r.headers["location"] and "\n" not in r.headers["location"]


def test_it_works_in_local_mode(tmp_path, small_index, fake_embedder):
    app = create_app(tmp_path / "site", secret=SECRET, record_home=small_index, embedder_factory=fake_embedder,
                     local=True)
    c = TestClient(app, base_url="http://127.0.0.1:8766", follow_redirects=False, client=("127.0.0.1", 50000))
    page = c.get("/record/compare", params={"q": "wool tariff", "b_cut": "80"})
    assert page.status_code == 200 and sides(page.text)["a"]
    assert c.post("/record/compare/save", data=save_form(page.text, "b")).status_code == 303
    conn = db.connect(db.db_path(tmp_path / "site"))
    assert db.get_setting(conn, "search_match_threshold_pct") == "80"
    conn.close()


def test_the_search_page_and_settings_link_to_it(rec):
    page = rec.get("/record/results", params={"q": "wool tariff", "from": "1870", "chamber": "senate"}).text
    link = html.unescape(re.search(r'<a href="(/record/compare[^"]*)">Compare settings</a>', page).group(1))
    assert "q=wool+tariff" in link and "from=1870" in link and "chamber=senate" in link
    assert "shown=" not in link and "mix=" not in link
    assert rec.get(link).status_code == 200
    assert '<a href="/record/compare">Compare settings side by side</a>' in rec.get("/settings").text
    assert '<a href="/record/compare">Compare settings</a>' in rec.get("/record").text
