"""Browse sources: the index looked through by source, year and day, without a search."""
import re
from dataclasses import replace
from datetime import date

import pytest

from crecsearch.testing import factories as f
from webapp import browse
from webapp.testing import globe_unit, new_client, wool_unit

GLOBE = "/record/browse/globe-paddle"
RECORD = "/record/browse/CRECB-digital"
LAWS = "/record/browse/statutes"


def text(html: str) -> str:
    return " ".join(re.sub(r"<[^>]+>", " ", html).split())


def names(html: str) -> list[str]:
    return re.findall(r'class="item-name"[^>]*>(.*?)</a>', html)


def bound(uid, day, chamber="senate", texts=("some words",), **kw):
    kw = {"source": "CRECB-digital", "volume": 3, "congress": 43, "session": 2, **kw}
    return f.unit_with(f.unit(uid, day=day, edition="bound", chamber=chamber, **kw), *[[t] for t in texts])


@pytest.fixture
def few_days(site_for):
    """Units stored out of printed order (10 before 9), two chambers, three days, one of them filed in 1875
    though it fell in January 1876."""
    return site_for([bound("V3-10", date(1875, 2, 3)), bound("V3-9", date(1875, 2, 3), texts=("one", "two")),
                     bound("V3-11", date(1875, 2, 3), "house"), bound("V3-12", date(1875, 2, 5), "house"),
                     bound("V3-13", date(1876, 1, 2), volume_year=1875), bound("V4-1", date(1877, 5, 1))])


def test_browsing_needs_a_sign_in(make_app, indexed):
    c = new_client(make_app(indexed))
    for path in ("/record/browse", RECORD, RECORD + "/1875", RECORD + "/1875/1875-02-03"):
        assert c.get(path).headers["location"] == "/login"


def test_the_top_bar_has_both_tabs_and_marks_the_open_one(rec):
    def current(path):
        return re.findall(r'<a href="([^"]+)" aria-current="page"', rec.get(path).text)

    assert current("/record") == ["/record"] and current("/record/results?q=wool") == ["/record"]
    assert current("/record/browse") == ["/record/browse"] and current(RECORD + "/1875") == ["/record/browse"]
    assert current("/record/debate/U1-d0") == ["/record"] and current("/record/debate/U1-d0?browse=1") == ["/record/browse"]
    assert current("/record/history") == []


def test_every_source_is_listed_with_its_years(rec_both):
    html = rec_both.get("/record/browse").text
    assert re.findall(r'class="shelf-name" href="([^"]+)"', html) == ["/record/browse/globe", RECORD, LAWS]
    assert "Debates in Congress from 1833 to 1873" in html and "1890 to 1891" in text(html)


def test_browsing_never_ranks_or_loads_the_model(make_app, indexed, count_ranks):
    from webapp.testing import signed_in_client

    def broken(*a, **kw):
        raise AssertionError("the model was asked for")
    c = signed_in_client(make_app(indexed, broken))
    for path in ("/record/browse", RECORD, RECORD + "/1875", RECORD + "/1875/1875-02-03"):
        assert c.get(path).status_code == 200
    assert count_ranks() == 0


def test_no_index_says_so(rec_empty):
    for path in ("/record/browse", RECORD, RECORD + "/1875", RECORD + "/1875/1875-02-03"):
        r = rec_empty.get(path)
        assert r.status_code == 200 and "isn&#39;t on this server yet" in r.text


def test_years_link_and_a_gap_shows(few_days):
    html = few_days.get(RECORD).text
    assert f'href="{RECORD}/1875"' in html and f'href="{RECORD}/1877"' in html
    assert f'href="{RECORD}/1876"' not in html and "1876 Nothing" in text(html)
    assert "1875 6 passages" in text(html) and "1877 1 passage" in text(html)


def test_a_year_is_a_calendar_of_its_days(few_days):
    html = few_days.get(RECORD + "/1875").text
    assert re.findall(r"<caption>(.*?)</caption>", html) == ["February 1875", "January 1876"]
    assert "6 debates on 3 days" in text(html)
    assert re.findall(r'<a href="([^"]+)" title="([^"]+)"', html) == [
        (RECORD + "/1875/1875-02-03", "Wednesday, February 3, 1875: 4 debates"),
        (RECORD + "/1875/1875-02-05", "Friday, February 5, 1875: 1 debate"),
        (RECORD + "/1875/1876-01-02", "Sunday, January 2, 1876: 1 debate")]
    assert f'href="{RECORD}/1877"' in html   # the next year that has anything


def test_a_year_can_be_narrowed_to_a_chamber(few_days):
    html = few_days.get(RECORD + "/1875?chamber=house").text
    assert "2 debates on 2 days" in text(html) and "1875-02-05?chamber=house" in html
    assert few_days.get(RECORD + "/1875?chamber=nonsense").status_code == 200


def test_a_day_lists_its_debates_in_printed_order(few_days):
    html = few_days.get(RECORD + "/1875/1875-02-03").text
    assert names(html) == ["HEADING 0 OF V3-9", "HEADING 1 OF V3-9", "HEADING 0 OF V3-10", "HEADING 0 OF V3-11"]
    assert [text(h) for h in re.findall(r"<h2>(.*?)</h2>", html)] == ["Senate", "House"]
    assert "Next day" in html and "February 5, 1875" in html and "Previous day" not in html
    only = few_days.get(RECORD + "/1875/1875-02-03?chamber=house").text
    assert names(only) == ["HEADING 0 OF V3-11"]


def test_a_debate_with_no_chamber_marked_stays_where_it_was_printed(site_for):
    """In the Globe about 1 debate in 70 has no chamber: moved to the end, the day would no longer read in order."""
    unit, debates = f.unit_with(f.unit("G1", source="globe", day=date(1866, 5, 15), edition="bound", chamber="senate",
                                       congress=39, session=1, volume=36), ["a"], ["b"], ["c"], ["d"])
    for n, chamber in ((1, "unknown"), (3, "house")):
        debates[n] = (replace(debates[n][0], chamber=chamber), debates[n][1])
    c = site_for([(unit, debates)])
    html = c.get("/record/browse/globe/1866/1866-05-15").text
    assert names(html) == [f"HEADING {n} OF G1" for n in range(4)]
    assert re.findall(r"<h2>(.*?)</h2>", html) == ["Senate", "House"] and html.count("chamber not marked") == 1
    only = c.get("/record/browse/globe/1866/1866-05-15?chamber=unknown").text
    assert names(only) == ["HEADING 1 OF G1"] and "<h2>Chamber not marked</h2>" in only


def test_a_session_s_appendix_comes_after_its_debates(site_for):
    """The Appendix is bound behind the debates, though "appendix" sorts before "part" and before "...-2"."""
    def unit(uid, n):
        return f.unit_with(f.unit(uid, source="globe-paddle", day=date(1854, 5, 3), edition="bound", chamber="house",
                                  congress=33, session=1, volume=23), [f"text {n}"])
    ids = ["congress-33-session-1-part-1", "congress-33-session-1-part-2", "congress-33-session-1-appendix"]
    c = site_for([unit(uid, n) for n, uid in enumerate(reversed(ids))])
    assert names(c.get(GLOBE + "/1854/1854-05-03").text) == [f"HEADING 0 OF {uid}" for uid in ids]
    assert f"/record/debate/{ids[2]}-d0?browse=1" in c.get(f"/record/debate/{ids[1]}-d0?browse=1").text


def test_text_is_escaped_and_cut(rec):
    html = rec.get(RECORD + "/1875/1875-02-03").text
    assert "&lt;b&gt;wool&lt;/b&gt;" in html and "<b>wool" not in html
    assert browse._begins("word " * 100).endswith("word\u2026") and len(browse._begins("word " * 100)) <= browse.BEGINS + 1


@pytest.mark.parametrize("path", ["/record/browse/nope", RECORD + "/1801", RECORD + "/x", RECORD + "/1875/1875-02-04",
                                  RECORD + "/1875/1875-13-40", RECORD + "/1875/index-pages", RECORD + "/99999999999/1875-02-03", RECORD + "/" + "9" * 5000, RECORD + "/-1", RECORD + "/0",
                                  LAWS + "/1890/1890-10-01"])
def test_what_is_not_there_is_not_found(rec_both, path):
    assert rec_both.get(path).status_code == 404


def test_a_globe_debate_is_under_its_own_year(site_for):
    """A Globe unit is a whole session: its debates are filed by their own dates, not the unit's."""
    unit, debates = f.unit_with(f.unit("G1", source="globe", day=date(1861, 12, 2), edition="bound", chamber="house",
                                       congress=37, session=2, volume=32), ["first"], ["second"])
    debates[1] = (replace(debates[1][0], date=date(1862, 3, 4)), debates[1][1])
    c = site_for([(unit, debates)])
    assert "March 1862" in c.get("/record/browse/globe/1862").text
    assert "December 1861" in c.get("/record/browse/globe/1861").text
    assert names(c.get("/record/browse/globe/1862/1862-03-04").text) == ["HEADING 1 OF G1"]


def test_index_pages_are_kept_apart_from_the_days(rec_globe_paddle):
    html = rec_globe_paddle.get(GLOBE + "/1866").text
    assert "1 debate on 1 day" in text(html) and "Index and unnumbered pages (1)" in html
    assert names(rec_globe_paddle.get(GLOBE + "/1866/1866-05-10").text) == ["HEADING 0 OF P1"]
    papers = rec_globe_paddle.get(GLOBE + "/1866/index-pages").text
    assert names(papers) == ["HEADING 0 OF P2"] and "Index and front matter" in papers
    assert GLOBE + "/1866/index-pages" in rec_globe_paddle.get("/record/debate/P2-d0?browse=1").text


# ---- laws -----------------------------------------------------------------------------------

def law(n, kind="public-law", texts=("an act",)):
    return bound(f"STATUTE-26-Pg{n}", date(1890, 10, 1), kind, texts, source="statutes", volume=26)


def test_laws_are_listed_in_printed_order_private_ones_too(site_for):
    c = site_for([law(100), law(20, "private-law"), law(3, texts=("part one", "part two"))])
    html = c.get(LAWS + "/1890").text
    assert names(html) == [f"Title of STATUTE-26-Pg{n}" for n in (3, 20, 100)]
    assert "2 parts" in html and "STATUTE-26-Pg3-d1" in html and "1 to 3 of 3" in html
    assert names(c.get(LAWS + "/1890?chamber=private-law").text) == ["Title of STATUTE-26-Pg20"]


def test_laws_come_a_page_at_a_time(site_for, monkeypatch):
    monkeypatch.setattr(browse, "LAWS_PER_PAGE", 2)
    c = site_for([law(n) for n in range(1, 6)])
    first, mid, last = (c.get(LAWS + f"/1890?start={n}").text for n in (0, 2, 4))
    assert [len(names(p)) for p in (first, mid, last)] == [2, 2, 1]
    assert "start=2" in first and "Earlier in" not in first and "Earlier in" in mid and "start=4" in mid
    assert "Later in" not in last
    assert names(c.get(LAWS + "/1890?start=999").text) == names(first) == names(c.get(LAWS + "/1890?start=x").text)


# ---- the debate page ------------------------------------------------------------------------

def test_a_debate_opened_from_browsing_leads_back_to_its_day_and_on(few_days):
    html = few_days.get("/record/debate/V3-9-d1?browse=1").text
    assert f'href="{RECORD}/1875/1875-02-03"' in html and 'class="back"' not in html
    assert re.findall(r'class="step[^"]*" href="([^"]+)"', html) == ["/record/debate/V3-9-d0?browse=1",
                                                                     "/record/debate/V3-10-d0?browse=1"]
    filed = few_days.get("/record/debate/V3-13-d0?browse=1").text
    assert f'href="{RECORD}/1875/1876-01-02"' in filed and 'class="step' not in filed


def test_a_debate_opened_from_a_search_keeps_its_way_back(few_days):
    html = few_days.get("/record/debate/V3-9-d1?q=two+words").text
    assert 'class="back" href="/record/results?q=two%20words"' in html
    assert "/record/debate/V3-10-d0?q=two+words" in html and f'href="{RECORD}/1875/1875-02-03"' in html


def test_a_law_leads_on_through_its_parts_to_the_next_law(site_for):
    c = site_for([law(100), law(3, texts=("part one", "part two"))])
    html = c.get("/record/debate/STATUTE-26-Pg3-d1?browse=1").text
    assert re.findall(r'class="step[^"]*" href="([^"]+)"', html) == [
        "/record/debate/STATUTE-26-Pg3-d0?browse=1", "/record/debate/STATUTE-26-Pg100-d0?browse=1"]
    assert f'href="{LAWS}/1890"' in html


def test_a_law_leads_back_to_the_page_of_laws_it_is_on(site_for, monkeypatch):
    monkeypatch.setattr(browse, "LAWS_PER_PAGE", 2)
    c = site_for([law(n) for n in range(1, 6)])
    assert f'href="{LAWS}/1890?start=4"' in c.get("/record/debate/STATUTE-26-Pg5-d0?browse=1").text
    assert f'href="{LAWS}/1890"' in c.get("/record/debate/STATUTE-26-Pg2-d0?browse=1").text


def test_a_law_s_stand_in_date_is_not_shown(site_for):
    """A law signed before its volume's first year is stored under January 1; its citation has the true date."""
    c = site_for([bound("STATUTE-26-Pg1", date(1890, 1, 1), "public-law", source="statutes", volume=26), law(3)])
    page = text(c.get(LAWS + "/1890").text)
    assert "January 1, 1890" not in page and "Public laws, October 1, 1890" in page


def test_every_link_of_the_browse_pages_opens(site_for):
    c = site_for([wool_unit(), globe_unit(), law(3, texts=("one", "two"))])
    seen, todo = set(), ["/record/browse"]
    while todo:
        path = todo.pop()
        if path in seen:
            continue
        seen.add(path)
        r = c.get(path)
        assert r.status_code == 200, path
        assert not re.search(r"\sstyle\s*=|\son[a-z]+\s*=", r.text), path   # the site's Content-Security-Policy
        todo += [h.replace("&amp;", "&") for h in re.findall(r'href="(/record/(?:browse|debate)[^"]*)"', r.text)]
    assert len(seen) > 12
