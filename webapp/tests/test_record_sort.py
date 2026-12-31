"""The order of the results: the Sort by and then by menus, the address, the settings, and what
follows the order (the next results, the citations, the spreadsheet). No model, no network."""
import html
import io
import re
from datetime import date

import openpyxl
import pytest

from crecsearch import search as search_mod
from webapp import db
from webapp import search as ws
from webapp.testing import SORT_FACTS, post

CARD = 'class="result"'
DEBATES = [unit for unit in SORT_FACTS if not unit.startswith("L")]
CHAMBERS = ("senate", "house", "extensions")
SOURCES = ("globe", "CRECB-digital")        # in the order of the years they cover
KINDS = ("public-law", "private-law")


def results(c, **params):
    r = c.get("/record/results", params={"q": "wool tariff", **params})
    assert r.status_code == 200, r.text
    return r.text


def units(page: str) -> list[str]:
    """The units of the results, in the order shown."""
    return re.findall(r"HEADING 0 OF (\w+)", "\n".join(re.findall(r"<h2[^>]*>(.*?)</h2>", page, re.S)))


def day(unit: str) -> date:
    return date(*SORT_FACTS[unit][0])


def chamber(unit: str) -> int:
    return (CHAMBERS + KINDS).index(SORT_FACTS[unit][1])


def source(unit: str) -> int:
    return SOURCES.index(SORT_FACTS[unit][2])


def menus(page: str) -> list[tuple[str, str, list[tuple[str, str, bool]]]]:
    """The sort menus on the page: (what it sets, what is chosen, [(option, address, chosen)])."""
    out = []
    for block in re.findall(r'<details class="menu sort-menu".*?</details>', page, re.S):
        what, value = re.search(r'<span class="what">(.*?)</span>\s*<span class="value">(.*?)</span>', block, re.S).groups()
        options = [(label.strip(), html.unescape(href), "aria-current" in rest)
                   for href, rest, label in re.findall(r'<a href="([^"]*)"([^>]*)>(.*?)</a>', block, re.S)]
        out.append((what.strip(), value.strip(), options))
    return out


def line(page: str) -> str:
    return re.search(r'<strong id="results-line">(.*?)</strong>', page, re.S).group(1)


def set_settings(c, **values):
    assert post(c, "/settings", **dict(db.DEFAULTS, **values)).status_code == 303


@pytest.fixture
def best(rec_sort):
    """The debates best match first, as the page lists them with no order asked for."""
    order = units(results(rec_sort))
    assert sorted(order) == sorted(DEBATES)
    return order


def test_the_results_start_best_match_first_with_a_menu_to_change_it(rec_sort, best):
    page = results(rec_sort)
    (what, chosen, options), = menus(page)          # one menu: nothing to order inside best match
    assert (what, chosen) == ("Sort by", "Best match")
    assert [(label, now) for label, _href, now in options] == [
        ("Best match", True), ("Oldest first", False), ("Newest first", False), ("Chamber", False),
        ("Source", False)]
    assert all(href.startswith("/record/results?") and "q=wool+tariff" in href for _l, href, _n in options)
    assert [re.search(r"[?&]sort=(\w+)", href).group(1) for _l, href, _n in options] == [
        "relevance", "oldest", "newest", "chamber", "source"]
    assert line(page) == "1 to 6 of 6 matches"
    assert units(results(rec_sort, sort="relevance")) == best


def test_oldest_first_and_newest_first(rec_sort, best):
    oldest, newest = results(rec_sort, sort="oldest"), results(rec_sort, sort="newest")
    assert units(oldest) == sorted(best, key=day)                       # one day's debates: best match first
    assert units(newest) == sorted(best, key=lambda u: -day(u).toordinal())
    assert units(oldest)[:2] == ["G2", "G1"] and units(newest)[-2:] == ["G1", "G2"]
    assert line(oldest) == "1 to 6 of 6 matches, oldest first" and line(newest) == "1 to 6 of 6 matches, newest first"
    assert menus(oldest)[0][1] == "Oldest first" and menus(newest)[0][1] == "Newest first"
    assert "1. HEADING 0 OF G2" in oldest                               # numbered as shown


def test_by_chamber_and_by_source(rec_sort, best):
    by_chamber, by_source = results(rec_sort, sort="chamber"), results(rec_sort, sort="source")
    assert units(by_chamber) == sorted(best, key=chamber)
    assert [SORT_FACTS[u][1] for u in units(by_chamber)] == ["senate"] * 2 + ["house"] * 3 + ["extensions"]
    assert units(by_source) == sorted(best, key=source)
    assert [SORT_FACTS[u][2] for u in units(by_source)] == ["globe"] * 2 + ["CRECB-digital"] * 4
    assert line(by_chamber) == "1 to 6 of 6 matches, by chamber" and line(by_source) == "1 to 6 of 6 matches, by source"


def test_then_by_sets_the_order_inside_each_group(rec_sort, best):
    page = results(rec_sort, sort="chamber", then="oldest")
    assert units(page) == sorted(best, key=lambda u: (chamber(u), day(u))) == ["G2", "R1", "G1", "R2", "R3", "R4"]
    assert line(page) == "1 to 6 of 6 matches, by chamber, then oldest first"
    first, second = menus(page)
    assert (first[0], first[1], second[0], second[1]) == ("Sort by", "Chamber", "then by", "Oldest first")
    assert [(label, now) for label, _h, now in second[2]] == [
        ("Best match", False), ("Oldest first", True), ("Newest first", False), ("Source", False)]
    assert all("sort=chamber" in href for _l, href, _n in second[2])
    assert [re.search(r"[?&]then=(\w+)", href).group(1) for _l, href, _n in second[2]] == [
        "relevance", "oldest", "newest", "source"]
    by_day = results(rec_sort, sort="newest", then="source")
    assert units(by_day) == sorted(best, key=lambda u: (-day(u).toordinal(), source(u)))
    assert [label for label, _h, _n in menus(by_day)[1][2]] == ["Best match", "Chamber", "Source"]
    assert line(by_day) == "1 to 6 of 6 matches, newest first, then by source"


def test_changing_the_first_order_keeps_a_second_one_that_still_applies(rec_sort):
    page = results(rec_sort, sort="chamber", then="oldest")
    hrefs = {label: href for label, href, _n in menus(page)[0][2]}
    assert "then=oldest" in hrefs["Source"]                              # source, then oldest first
    assert "then=" not in hrefs["Newest first"] and "then=" not in hrefs["Best match"]
    assert "then=" not in hrefs["Oldest first"]


@pytest.mark.parametrize("params, same_as", [
    ({"sort": "relevance", "then": "oldest"}, {}),               # nothing is level on best match
    ({"sort": "oldest", "then": "newest"}, {"sort": "oldest"}),  # one day cannot be put in order by day
    ({"sort": "oldest", "then": "oldest"}, {"sort": "oldest"}),
    ({"sort": "chamber", "then": "chamber"}, {"sort": "chamber"}),
    ({"sort": "<b>", "then": "zebra"}, {}),
    ({"sort": "OLDEST"}, {}),
    ({"sort": ""}, {}),
    ({"then": "oldest"}, {}),
])
def test_an_order_that_cannot_apply_is_passed_over(rec_sort, params, same_as):
    page = results(rec_sort, **params)
    assert units(page) == units(results(rec_sort, **same_as)) and line(page) == line(results(rec_sort, **same_as))
    assert [m[:2] for m in menus(page)] == [m[:2] for m in menus(results(rec_sort, **same_as))]


def test_the_next_results_follow_the_order_without_searching_again(rec_many, count_ranks):
    first = results(rec_many, sort="newest", per="10")
    assert units(first) == [f"M{n:02d}" for n in range(29, 19, -1)]
    assert line(first) == "1 to 10 of 30 matches, newest first"
    more_link = html.unescape(re.search(r'<a class="more"[^>]*>', first).group(0))
    assert more_link.count("sort=newest") == 2                           # the link and the address the script asks
    more = rec_many.get("/record/more", params={"q": "wool tariff", "sort": "newest", "per": "10", "start": "10"})
    assert units(more.text) == [f"M{n:02d}" for n in range(19, 9, -1)] and 'id="result-11"' in more.text
    assert more.headers["X-Record-Line"] == "1 to 20 of 30 matches, newest first"
    assert units(results(rec_many, sort="oldest", per="10")) == [f"M{n:02d}" for n in range(10)]
    assert units(results(rec_many, sort="newest", shown="30"))[-1] == "M00"
    assert count_ranks() == 1                                            # every order came from the one kept list


def test_the_order_is_of_the_best_matches_kept(rec_many):
    set_settings(rec_many, search_keep="12", search_results="12")
    kept = units(results(rec_many))
    assert len(kept) == 12
    oldest = results(rec_many, sort="oldest")
    assert units(oldest) == sorted(kept) and line(oldest) == "1 to 12 of the 12 best matches, oldest first"


def test_citations_and_the_spreadsheet_follow_the_order(rec_sort):
    page = results(rec_sort, sort="oldest")
    shown = units(page)
    pages = {unit: f"S{n + 10}" for n, unit in enumerate(SORT_FACTS)}
    copied = re.search(r'<pre id="citations" hidden>(.*?)</pre>', page, re.S).group(1).split("\n")
    assert [re.search(r"Cong\. Rec\. (S\d+)", c).group(1) for c in copied if c.strip()] == [pages[u] for u in shown]
    export = html.unescape(re.search(r'<a id="export" href="([^"]+)"', page).group(1))
    assert "sort=oldest" in export
    sheet = rec_sort.get(export)
    rows = list(openpyxl.load_workbook(io.BytesIO(sheet.content)).active.iter_rows(values_only=True))[1:]
    assert [row[1] for row in rows] == [f"HEADING 0 OF {u}" for u in shown]
    assert [row[2] for row in rows] == sorted(row[2] for row in rows)


def test_the_order_stays_through_the_tabs_and_a_new_search(rec_sort):
    page = results(rec_sort, sort="chamber", then="newest")
    tabs = [html.unescape(href) for href in re.findall(r'<a role="tab"[^>]*href="([^"]+)"', page)]
    assert len(tabs) == 2 and all("sort=chamber" in href and "then=newest" in href for href in tabs)
    assert '<input type="hidden" name="sort" value="chamber">' in page    # the form searches again in this order
    assert '<input type="hidden" name="then" value="newest">' in page
    plain = results(rec_sort)
    assert 'name="sort"' not in plain and 'name="then"' not in plain      # the default needs no carrying
    assert 'name="sort"' not in rec_sort.get("/record").text


def test_statutes_are_sorted_by_kind_where_debates_are_by_chamber(rec_sort):
    words = {"tab": "statutes-at-large", "kind": ["public-law", "private-law"]}
    page = results(rec_sort, **words)
    best = units(page)
    assert sorted(best) == ["L1", "L2", "L3"]
    assert [label for label, _h, _n in menus(page)[0][2]] == [
        "Best match", "Oldest first", "Newest first", "Kind of statute", "Source"]
    by_kind = results(rec_sort, sort="chamber", then="oldest", **words)
    assert units(by_kind) == ["L3", "L1", "L2"]                          # public laws, then private laws
    assert line(by_kind) == "1 to 3 of 3 matches, by kind of statute, then oldest first"
    assert menus(by_kind)[0][1] == "Kind of statute"
    assert units(results(rec_sort, sort="newest", **words)) == ["L1", "L3", "L2"]


def test_one_result_has_nothing_to_sort(rec):
    one = results(rec, mix="0", sort="oldest")
    assert line(one) == "1 match" and menus(one) == []


def test_no_results_have_no_menu(rec):
    assert menus(results(rec, q="zebra", mix="0", sort="oldest")) == []


def test_the_order_to_start_from_is_a_setting(rec_sort, best):
    page = rec_sort.get("/settings").text
    for name in ("search_sort", "search_sort_then"):
        box = re.search(rf'<select name="{name}".*?</select>', page, re.S).group(0)
        assert re.findall(r'<option value="(\w+)"( selected)?>', box) == [
            ("relevance", " selected"), ("oldest", ""), ("newest", ""), ("chamber", ""), ("source", "")]
    assert "Record search: sort results by" in page and "Record search: then sort by" in page
    set_settings(rec_sort, search_sort="chamber", search_sort_then="oldest")
    start = results(rec_sort)
    assert units(start) == sorted(best, key=lambda u: (chamber(u), day(u)))
    assert line(start) == "1 to 6 of 6 matches, by chamber, then oldest first"
    assert 'name="sort"' not in start and 'name="then"' not in start      # the setting needs no carrying
    assert '<option value="chamber" selected>' in rec_sort.get("/settings").text
    asked = results(rec_sort, sort="relevance")                           # the address wins
    assert units(asked) == best and '<input type="hidden" name="sort" value="relevance">' in asked
    other = results(rec_sort, sort="source")                              # the setting's second order still applies
    assert units(other) == sorted(best, key=lambda u: (source(u), day(u)))
    dates = results(rec_sort, sort="newest")                              # and is passed over where it cannot
    assert units(dates) == sorted(best, key=lambda u: -day(u).toordinal())


def test_the_settings_order_reaches_the_next_results_and_the_spreadsheet(rec_many):
    set_settings(rec_many, search_sort="newest", search_results="10")
    assert units(results(rec_many)) == [f"M{n:02d}" for n in range(29, 19, -1)]
    more = rec_many.get("/record/more", params={"q": "wool tariff", "start": "10"})   # no order in the address
    assert units(more.text) == [f"M{n:02d}" for n in range(19, 9, -1)]
    assert more.headers["X-Record-Line"] == "1 to 20 of 30 matches, newest first"
    sheet = rec_many.get("/record/export.xlsx", params={"q": "wool tariff"})
    rows = list(openpyxl.load_workbook(io.BytesIO(sheet.content)).active.iter_rows(values_only=True))[1:]
    assert [row[1] for row in rows] == [f"HEADING 0 OF M{n:02d}" for n in range(29, 19, -1)]


def test_the_setting_says_where_its_second_order_is_used(rec_sort):
    page = html.unescape(rec_sort.get("/settings").text)
    assert ("Record search: then sort by (for results that tie on the first; also used when you pick "
            "another order on the results page)") in page


@pytest.mark.parametrize("name", ["search_sort", "search_sort_then"])
@pytest.mark.parametrize("value", ["", "date", "Oldest", "oldest first", "<b>"])
def test_the_setting_takes_only_the_orders_there_are(rec_sort, data_dir, name, value):
    r = post(rec_sort, "/settings", **dict(db.DEFAULTS, **{name: value}))
    assert r.status_code == 400 and "choose one of the orders listed" in html.unescape(r.text)
    conn = db.connect(db.db_path(data_dir))
    try:
        assert db.get_setting(conn, name) == "relevance"
    finally:
        conn.close()


def test_a_change_of_order_is_not_another_past_search(rec_sort):
    results(rec_sort)
    results(rec_sort, sort="oldest")
    results(rec_sort, sort="chamber", then="newest")
    listed = re.findall(r'<a class="again" href="([^"]+)">', rec_sort.get("/record/history").text)
    assert len(listed) == 1 and "sort=" not in listed[0] and "then=" not in listed[0]


def test_compare_settings_is_asked_without_the_order(rec_sort):
    page = results(rec_sort, sort="chamber", then="newest")
    href = html.unescape(re.search(r'<a href="(/record/compare[^"]*)">Compare settings</a>', page).group(1))
    assert "q=wool+tariff" in href and "sort=" not in href and "then=" not in href


def test_the_menus_name_every_order_the_search_engine_has():
    assert list(ws.SORT_LABELS) == ["relevance", *search_mod.SORTS]


@pytest.mark.parametrize("sort, then, follows", [
    ("chamber", "oldest", True), ("source", "chamber", True), ("oldest", "source", True), ("newest", "chamber", True),
    ("relevance", "oldest", False), ("chamber", "relevance", False), ("oldest", "newest", False),
    ("newest", "newest", False), ("source", "source", False)])
def test_what_a_second_order_can_follow(sort, then, follows):
    assert ws.can_follow(sort, then) is follows
