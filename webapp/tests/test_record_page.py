"""The search page as the browser gets it: real form fields, nothing inline (the site's
Content-Security-Policy is default-src 'self'), its own fonts, and the hooks the script and the
page pane hang on. How it looks and how the script behaves are checked in a browser, not here."""
import re

import pytest
from fastapi.testclient import TestClient

from webapp import db
from webapp.app import create_app
from webapp.testing import SECRET, globe_paddle_units, wool_unit

PAGES = ["/record", "/record/results?q=wool+tariff", "/record/debate/{debate_id}?q=wool"]


def results(c, **params):
    return c.get("/record/results", params={"q": "wool tariff", **params})


@pytest.fixture
def debate_id(rec):
    return re.search(r'href="/record/debate/([^"?]+)\?', results(rec).text).group(1)


@pytest.fixture
def local_client(tmp_path, small_index, fake_embedder):
    app = create_app(tmp_path / "site", secret=SECRET, record_home=small_index, embedder_factory=fake_embedder,
                     local=True)
    return TestClient(app, base_url="http://127.0.0.1:8766", follow_redirects=False, client=("127.0.0.1", 50000))


@pytest.mark.parametrize("path", PAGES)
def test_pages_keep_to_the_content_security_policy(rec, path, debate_id):
    r = rec.get(path.format(debate_id=debate_id))
    html = r.text
    assert r.status_code == 200
    assert not re.search(r"\sstyle\s*=", html) and not re.search(r"<script(?![^>]*\ssrc=)", html) and "<style" not in html
    assert not re.search(r'(src|href)="https?://(?!www\.govinfo\.gov|archive\.org|example\.test)', html)   # nothing loaded from elsewhere
    assert not re.search(r"\son[a-z]+\s*=", html)  # no inline handlers either


def test_assets_are_served_by_the_site(rec):
    for name, kind in [("record.css", "text/css"), ("record.js", "javascript"), ("inter-latin.woff2", "font/woff2"),
                       ("source-serif-4-latin.woff2", "font/woff2"), ("source-serif-4-latin-italic.woff2", "font/woff2")]:
        r = rec.get(f"/static/{name}")
        assert r.status_code == 200 and kind in r.headers["content-type"], name
    css = rec.get("/static/record.css").text
    assert "fonts.googleapis" not in css and "http" not in css
    for name in ("inter-latin.woff2", "source-serif-4-latin.woff2", "source-serif-4-latin-italic.woff2"):
        assert f'url("/static/{name}")' in css
    notice = rec.get("/static/FONTS-OFL.txt").text
    assert "SIL OPEN FONT LICENSE" in notice and "Inter" in notice and "Source" in notice


@pytest.mark.parametrize("path", PAGES)
def test_pages_use_the_search_site_look(rec, path, debate_id):
    html = rec.get(path.format(debate_id=debate_id)).text
    assert '<link rel="stylesheet" href="/static/record.css">' in html and "/static/site.css" not in html
    assert '<script src="/static/record.js"></script>' in html


def test_the_controls_are_real_form_fields(rec_both):
    html = rec_both.get("/record").text
    for field in ('name="q"', 'maxlength="2000"', 'name="source"', 'name="from"', 'name="to"', 'name="chamber"',
                  'type="range" name="mix" min="0" max="100" step="5"', 'name="per"', 'name="kind"'):
        assert field in html
    assert html.count('name="source"') == 3 and "Statutes at Large" in html and "Not a scan." in html
    form = re.search(r'<form method="get" action="/record/results"[^>]*id="search-form".*?</form>', html, re.S).group(0)
    for field in ('name="q"', 'name="source"', 'name="from"', 'name="to"', 'name="chamber"', 'name="mix"',
                  'name="per"', 'name="kind"', 'type="submit"'):
        assert field in form, field  # one form sends them all, with or without the script


def test_form_shows_what_the_address_says(rec_both):
    html = rec_both.get("/record/results", params={"q": "wool", "source": ["globe"], "from": "1860", "mix": "35", "per": "50"}).text
    assert re.search(r'name="source" value="globe"[^>]*checked', html) and not re.search(r'name="source" value="statutes"[^>]*checked', html)
    assert 'value="1860"' in html and 'value="35"' in html and "Meaning 0.35, exact words 0.65" in html
    assert re.search(r'name="per" value="50"[^>]*checked', html) and not re.search(r'name="per" value="25"[^>]*checked', html)
    assert "1 of 3 sources" in html and "From 1860" in html


def test_show_the_next_is_a_link_that_works_without_the_script(rec_many):
    html = results(rec_many).text
    assert re.search(r'id="more" href="/record/results\?[^"]*shown=50[^"]*"', html) and "Show the next 5" in html


def test_more_answers_with_the_new_results_line(rec_many):
    more = rec_many.get("/record/more", params={"q": "wool tariff", "start": "25"})
    assert more.headers["X-Record-Line"] == "1 to 30 of 30 matches"
    part = rec_many.get("/record/more", params={"q": "wool tariff", "per": "10", "start": "10"})
    assert part.headers["X-Record-Line"] == "1 to 20 of 30 matches"
    past = rec_many.get("/record/more", params={"q": "wool tariff", "start": "99999"})
    assert past.headers["X-Record-Line"] == "1 to 30 of 30 matches"


def test_top_bar_on_the_server(rec):
    html = rec.get("/record").text
    bar = re.search(r'<header class="bar">.*?</header>', html, re.S).group(0)
    assert '<a class="brand" href="/record">Record search</a>' in bar
    assert 'id="status"' in bar
    assert '<a href="/record/history">Past searches</a>' in bar and '<a href="/settings">Settings</a>' in bar
    assert '<a href="/">Batches</a>' in bar and "ann" in bar and "Sign out" in bar and 'name="csrf"' in bar


def test_top_bar_in_local_mode(local_client):
    html = local_client.get("/record").text
    bar = re.search(r'<header class="bar">.*?</header>', html, re.S).group(0)
    assert 'id="status"' in bar and "Past searches" in bar and '<a href="/settings">Settings</a>' in bar
    assert "Batches" not in bar and "Sign out" not in bar and "/logout" not in html


def test_each_source_carries_its_note(rec_both):
    html = rec_both.get("/record").text
    assert "Point at a source to see what it is and where its text comes from." in html
    notes = re.findall(r'<div class="source-note">(.*?)</div>', html, re.S)
    assert len(notes) == 3
    globe = next(n for n in notes if "Congressional Globe" in n)
    assert "Debates in Congress from 1833 to 1873, before the Congressional Record began." in globe
    assert "Cited as" in globe and "Cong. Globe, 39th Cong., 1st Sess. 2544 (1866)" in globe
    statutes = next(n for n in notes if "Statutes at Large" in n)
    assert "GovInfo&#39;s digital text. Not a scan." in statutes or "GovInfo's digital text. Not a scan." in statutes
    assert "All sources" in html and "1 passage" in html  # each row: years and how much it holds


def test_years_menu_has_quick_picks_and_a_strip(rec_both):
    html = results(rec_both, **{"from": "1866", "to": "1875"}).text
    assert "What each source covers. Yellow is the range you picked." in html
    picks = re.findall(r'<button type="button" class="pick[^"]*" data-from="(\d*)" data-to="(\d*)">([^<]+)</button>', html)
    assert ("", "", "All years") in picks and ("1866", "1866", "Congressional Globe years, 1866") in picks
    assert ("1890", "1891", "Statutes at Large years, 1890 to 1891") in picks
    # the index runs 1866 to 1891: 26 years across the strip
    assert html.count('<rect class="covers"') == 3 and html.count('<rect class="chosen"') == 3
    assert '<rect class="covers" x="0%" y="3" width="3.85%" height="14" rx="3">' in html        # Globe, 1866
    assert '<rect class="covers" x="34.62%" y="3" width="3.85%" height="14" rx="3">' in html    # Record, 1875
    assert '<rect class="covers" x="92.31%" y="3" width="7.69%" height="14" rx="3">' in html    # Statutes, 1890 to 1891
    assert '<rect class="chosen" x="0%" y="0" width="38.46%" height="20">' in html              # 1866 to 1875
    assert 'data-first="1866" data-last="1891"' in html
    assert re.search(r'<text[^>]*>1866</text>', html) and re.search(r'<text[^>]*>1891</text>', html)


def test_years_strip_with_no_years_chosen_marks_everything(rec_both):
    html = rec_both.get("/record").text
    assert '<rect class="chosen" x="0%" y="0" width="100%" height="20">' in html
    assert "All years" in html


def test_years_strip_keeps_a_chosen_range_outside_the_index_on_the_strip(rec_both):
    html = results(rec_both, **{"from": "1700", "to": "1870"}).text
    assert '<rect class="chosen" x="0%" y="0" width="19.23%" height="20">' in html   # 1866 to 1870 of 1866 to 1891
    later = results(rec_both, **{"from": "1950", "to": "1960"}).text
    assert '<rect class="chosen" x="100%" y="0" width="0%" height="20">' in later


def test_how_to_match_has_21_ticks_and_its_labels(rec):
    html = rec.get("/record").text
    ticks = re.search(r'<span class="ticks" aria-hidden="true">(.*?)</span>', html, re.S).group(1)
    assert ticks.count("<i></i>") == 21
    for words in ("How to match", "Exact words only", "Even", "Meaning only", "Meaning 0.70, exact words 0.30",
                  "Results at a time", "More options", "Fewer options"):
        assert words in html, words
    assert '<a href="/record/compare">Compare settings</a>' in html


def test_how_to_match_reads_plainly_at_both_ends(rec):
    assert '<output id="mix-text" for="mix">Exact words only</output>' in results(rec, mix="0").text
    assert '<output id="mix-text" for="mix">Meaning only</output>' in results(rec, mix="100").text
    assert '<output id="mix-text" for="mix">Meaning 0.50, exact words 0.50</output>' in results(rec, mix="50").text


def test_more_options_open_only_when_one_of_them_is_not_the_default(rec_both):
    closed = rec_both.get("/record").text
    assert re.search(r'<div id="more-options" class="more-options">', closed)
    for params in ({"mix": "35"}, {"per": "50"}, {"kind": "private-law"}):
        opened = results(rec_both, **params).text
        assert re.search(r'<div id="more-options" class="more-options open">', opened), params


def test_kinds_and_index_pages_show_only_when_the_index_has_them(site_for):
    plain = site_for([wool_unit()]).get("/record").text
    assert "Kinds of statute" not in plain and "Hide index and table pages" not in plain
    assert "Hide index and table pages" in site_for([wool_unit(), *globe_paddle_units()]).get("/record").text


def test_statutes_index_offers_the_kinds_menu(rec_both):
    html = rec_both.get("/record").text
    assert "Kinds of statute" in html and "All but private laws" in html
    assert re.search(r'name="kind" value="public-law"[^>]*checked', html)
    assert not re.search(r'name="kind" value="private-law"[^>]*checked', html)


def test_results_carry_the_hooks_for_the_script_and_the_page_pane(rec_both):
    html = results(rec_both).text
    assert re.search(r'<aside id="pane"[^>]*hidden', html)
    assert re.search(r'<button type="button" class="see-page" data-passage="[^"]+" data-citation="[^"]+"[^>]*>See it on the page</button>', html)
    assert re.search(r'<button type="button" class="copy-citation" data-citation="[^"]+">Copy citation</button>', html)
    assert re.search(r'<progress class="focus-bar" max="\d+" value="\d+"[^>]*>', html)
    assert 'role="tablist"' in html and html.count('role="tab"') == 2
    assert '<input type="hidden" name="tab" value="debates">' in html  # searching again stays on the open tab
    assert "Copy all citations" in html and "Export to Excel" in html


def test_a_new_search_from_the_statutes_tab_stays_there(rec_both):
    html = results(rec_both, tab="statutes-at-large").text
    assert '<input type="hidden" name="tab" value="statutes-at-large">' in html
    assert '<input type="hidden" name="tab"' not in rec_both.get("/record").text


def test_whole_debate_page_has_the_pane_and_a_way_back(rec, debate_id):
    html = rec.get(f"/record/debate/{debate_id}?q=wool").text
    assert re.search(r'<aside id="pane"[^>]*hidden', html) and html.count('class="see-page"') == 2
    assert '<a class="back" href="/record/results?q=wool">Back to the results</a>' in html and "<mark>" in html
    plain = rec.get(f"/record/debate/{debate_id}").text
    assert '<a class="back" href="/record">Back to the search</a>' in plain


EDGE = r'<div id="pane-edge" class="pane-edge" role="separator" aria-orientation="vertical"[^>]*tabindex="0"[^>]*hidden>'


def test_the_line_between_the_results_and_the_page_is_there_to_drag(rec, data_dir, debate_id):
    for address in ("/record", "/record/results?q=wool", f"/record/debate/{debate_id}?q=wool"):
        html = rec.get(address).text
        edge, pane = re.search(EDGE, html), re.search(r'<aside id="pane"[^>]*>', html)
        assert edge and pane and edge.start() < pane.start(), address   # the line comes before the page
        assert 'aria-label="Width of the page' in edge.group(0)
        assert 'data-wide="0"' in pane.group(0), address                # the standard width, until it is dragged
    conn = db.connect(db.db_path(data_dir))
    db.set_setting(conn, "search_pane_pct", "55")
    conn.close()
    for address in ("/record", "/record/results?q=wool", f"/record/debate/{debate_id}?q=wool"):
        assert re.search(r'<aside id="pane"[^>]*data-wide="55"', rec.get(address).text), address


def test_error_pages_of_the_search_site_keep_its_look(rec):
    r = rec.get("/record/debate/no-such-debate")
    assert r.status_code == 404 and "/static/record.css" in r.text and 'href="/record"' in r.text


def test_settings_in_local_mode_keeps_the_search_look(local_client):
    html = local_client.get("/settings").text
    assert "/static/record.css" in html and "/static/site.css" not in html and '<header class="bar">' in html
    assert "Search settings" in html and 'name="search_keep"' in html and 'name="csrf"' in html


def test_settings_on_the_server_keeps_the_site_look(rec):
    html = rec.get("/settings").text
    assert "/static/site.css" in html and "/static/record.css" not in html and "Site settings" in html


def test_a_special_session_is_named_not_numbered():
    from webapp import search as ws

    assert ws.congress_label(43, 0) == "43rd Cong., Spec. Sess."   # as the citations say it
    assert ws.congress_label(43, 2) == "43rd Cong., 2d Sess." and ws.congress_label(11, 4) == "11th Cong., 4th Sess."
