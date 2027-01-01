"""Passages in a row shown as one text with one citation: the results, the settings, the
spreadsheet, the page pane and correcting. No model, no network."""
import html
import io
import re

import openpyxl
import pytest

from crecsearch.index import Index
from crecsearch.pagecache import can_render
from webapp import auth, corrections, db
from webapp import search as ws
from webapp.app import create_app
from webapp.testing import (JOINED_GAP, JOINED_LONG, JOINED_ROW, PANE_FIRST_HALF, PANE_SECOND_HALF, SECRET,
                            AnyTemplateOutlook, add_units, fake_embedder_factory, joined_units, pane_pdf, post,
                            signed_in_client)

needs_renderer = pytest.mark.skipif(not can_render(), reason="needs pypdfium2 and pillow")
ROW = "\n\n".join(text for text, _page in JOINED_ROW)
GAP = [text for text, _page in JOINED_GAP]


@pytest.fixture
def app(data_dir, clock, record_home):
    add_units(record_home, joined_units())
    return create_app(data_dir, secret=SECRET, adapter_factory=AnyTemplateOutlook, clock=clock, record_home=record_home,
                      embedder_factory=fake_embedder_factory, page_download=pane_pdf, page_fetch=lambda url: b"")


def set_settings(c, **values):
    assert post(c, "/settings", **dict(db.DEFAULTS, **values)).status_code == 303


@pytest.fixture
def ann(app, data_dir):
    conn = db.connect(db.db_path(data_dir))
    auth.set_correct(conn, "ann", True)
    conn.close()
    c = signed_in_client(app)
    set_settings(c, search_passages="3")
    return c


def cards(c, **params) -> dict[str, str]:
    """The results' cards by their debate: {"ROW": the card's HTML, ...}."""
    r = c.get("/record/results", params={"q": "wool tariff", "mix": "0", **params})
    assert r.status_code == 200, r.text
    found = re.findall(r'<article class="result".*?</article>', r.text, re.S)
    return {re.search(r"THE (\w+) DEBATE", card).group(1): card for card in found}


def quotes(card: str) -> list[str]:
    """What each blockquote of a card says, marks taken out."""
    return [html.unescape(re.sub(r"</?mark>", "", q)) for q in re.findall(r"<blockquote>(.*?)</blockquote>", card, re.S)]


def cites(card: str) -> list[str]:
    return re.findall(r'<span class="citation">(.*?)</span>', card)


def buttons(card: str) -> list[dict]:
    return [dict(re.findall(r'(data-[a-z]+)="([^"]*)"', b)) for b in re.findall(r'<button[^>]*class="see-page"[^>]*>', card)]


def stored(home, passage: str) -> str:
    with Index(home, readonly=True) as ix:
        return ix.passage(passage).text


def pane(c, passage: str, to: str | None = None, **params) -> dict:
    r = c.get("/record/pane", params={"p": passage, "q": "wool", **({"to": to} if to else {}), **params})
    assert r.status_code == 200, r.text
    return r.json()


def text_of(answer: dict) -> str:
    return html.unescape(re.sub(r"</?mark>", "", answer["text"]))


def save(c, text: str, passage: str, to: str | None = None, **changes):
    ask = pane(c, passage, to)["correct"]
    return c.post("/record/correct", data={"p": passage, **({"to": to} if to else {}), "base": ask["base"],
                                           "csrf": ask["csrf"], "text": text, **changes})


# ---- the results ------------------------------------------------------------------------------

def test_passages_in_a_row_are_one_text_with_one_citation(ann):
    set_settings(ann, search_passages="3", search_excerpt_chars="2000")
    card = cards(ann)["ROW"]
    (text,) = quotes(card)
    assert cites(card) == ["40 Cong. Rec. 7-9 (1906)"]
    assert text.rstrip("…") in ROW and text.startswith("The wool tariff came up first")
    assert text.count("Mr. ALLEN said the tariff on wool") == 1     # the paragraph two passages hold, once
    assert text.count("Mr. BATES held that the wool tariff") == 1
    assert "ab119.\n\nCd0 cd1" in text                             # paragraphs as the Record has them
    assert buttons(card) == [{"data-passage": "ROW-0", "data-last": "ROW-2", "data-citation": "40 Cong. Rec. 7-9 (1906)"}]
    assert 'href="/record/save?p=ROW-0&amp;to=ROW-2&amp;q=wool%20tariff"' in card
    assert card.count('class="copy-citation"') == 1 and 'data-citation="40 Cong. Rec. 7-9 (1906)"' in card
    assert "Whole debate (3 passages)" in card
    assert card.count("<mark>wool</mark>") == 4 and card.count("<mark>tariff</mark>") == 4


def test_a_long_paragraph_cut_in_three_reads_as_one_paragraph_again(ann):
    set_settings(ann, search_passages="3", search_excerpt_chars="2000")
    card = cards(ann)["LONG"]
    (text,) = quotes(card)
    assert cites(card) == ["40 Cong. Rec. 12 (1906)"]
    assert "\n" not in text and text.rstrip("…") in JOINED_LONG
    assert "mn299. Wool tariff speech two" in text and "op299. Wool tariff speech three" in text


def test_passages_with_one_between_them_stay_apart(ann):
    card = cards(ann)["GAP"]
    assert cites(card) == ["40 Cong. Rec. 20 (1906)", "40 Cong. Rec. 22 (1906)"]
    assert len(quotes(card)) == 2 and all("data-last" not in b for b in buttons(card))
    assert [b["data-passage"] for b in buttons(card)] == ["GAP-0", "GAP-2"]


def test_a_joined_text_shows_everything_from_its_first_match_to_its_last(ann):
    card = cards(ann)["ROW"]                    # excerpts of 300 characters, the site's standard
    (text,) = quotes(card)
    assert text.endswith("…") and not text.startswith("…")
    shown = text.rstrip("…")
    assert shown in ROW and shown.startswith("The wool tariff came up first")
    assert "The wool tariff was then put to the vote" in shown and "kl99." not in shown


def test_short_excerpts_of_a_joined_text_keep_its_one_citation(ann):
    """Each passage's excerpt comes from the part that is its own, so nothing is shown twice."""
    set_settings(ann, search_passages="3", search_join_excerpt="matches")
    card = cards(ann)["ROW"]
    (text,) = quotes(card)
    assert cites(card) == ["40 Cong. Rec. 7-9 (1906)"]
    parts = text.split("…\n\n…")
    assert len(parts) == 3 and all(len(part) <= 301 for part in parts)
    assert parts[0].startswith("The wool tariff came up first")
    assert "gh119.\n\nMr. BATES held that the wool tariff" in parts[1]          # a paragraph break inside an excerpt
    assert parts[2].startswith("The wool tariff was then put to the vote") and parts[2].endswith("…")
    assert all(part.rstrip("…") in ROW for part in parts)


def test_short_excerpts_that_meet_are_one(ann, record_home):
    """Review: where one passage's excerpt ended at its end and the next one's began at its
    start, the two were shown apart, with … between them, though no word lies between."""
    from types import SimpleNamespace

    from crecsearch import joined
    from webapp.search import joined_excerpt

    with Index(record_home, readonly=True) as ix:
        first, second = (ix.passage(f"LONG-{n}") for n in (0, 1))
    one = joined.join([first, second])
    assert one.meetings[0].kind == "same"
    end, start = first.text.rindex(" ") + 1, second.text.index(" ")
    hits = [SimpleNamespace(passage=first, highlight=[(end, len(first.text))], phrases=[]),
            SimpleNamespace(passage=second, highlight=[(0, start)], phrases=[])]
    shown = str(joined_excerpt(one, hits, 300, "matches"))
    assert "…\n\n…" not in shown and shown.startswith("…") and shown.endswith("…")
    assert f"<mark>{first.text[end:]}</mark> <mark>{second.text[:start]}</mark>" in shown


def test_a_choice_that_is_not_offered_is_refused_in_words_that_fit_it(ann):
    r = post(ann, "/settings", **dict(db.DEFAULTS, search_join_excerpt="sideways"))
    assert r.status_code == 400
    assert re.findall(r"<li>(.*?)</li>", html.unescape(r.text)) == [
        "Record search: of passages shown as one text, show: choose one of those listed."]


def test_joining_can_be_turned_off(ann):
    set_settings(ann, search_passages="3", search_join_passages="0")
    card = cards(ann)["ROW"]
    assert len(quotes(card)) == 3
    assert sorted(cites(card)) == ["40 Cong. Rec. 7 (1906)", "40 Cong. Rec. 7-8 (1906)", "40 Cong. Rec. 8-9 (1906)"]
    assert all("data-last" not in b for b in buttons(card))


def test_one_passage_for_each_result_is_shown_as_before(ann):
    set_settings(ann, search_passages="1")
    card = cards(ann)["ROW"]
    assert len(quotes(card)) == 1 and len(cites(card)) == 1 and "data-last" not in card and "&amp;to=" not in card


def test_the_citations_to_copy_and_the_spreadsheet_follow_the_joined_texts(ann):
    r = ann.get("/record/results", params={"q": "wool tariff", "mix": "0"})
    listed = html.unescape(re.search(r'<pre id="citations" hidden>(.*?)</pre>', r.text, re.S).group(1)).split("\n")
    assert "40 Cong. Rec. 7-9 (1906)" in listed and "40 Cong. Rec. 7 (1906)" not in listed
    assert "40 Cong. Rec. 20 (1906)" in listed and "40 Cong. Rec. 22 (1906)" in listed
    sheet = openpyxl.load_workbook(io.BytesIO(ann.get("/record/export.xlsx", params={"q": "wool tariff", "mix": "0"}).content))
    rows = {row[0]: row for row in sheet.active.iter_rows(min_row=2, values_only=True)}
    assert rows["40 Cong. Rec. 7-9 (1906)"][ws.EXPORT_COLUMNS.index("Excerpt")] == ROW
    assert "40 Cong. Rec. 12 (1906)" in rows and "40 Cong. Rec. 7 (1906)" not in rows


def test_the_settings_page_offers_both(ann):
    page = ann.get("/settings").text
    assert 'name="search_join_passages"' in page and 'name="search_join_excerpt"' in page
    assert post(ann, "/settings", **dict(db.DEFAULTS, search_join_excerpt="sideways")).status_code == 400


# ---- the page pane ------------------------------------------------------------------------------

def test_the_pane_opens_the_whole_joined_text(ann):
    answer = pane(ann, "ROW-0", "ROW-2")
    assert answer["citation"] == "40 Cong. Rec. 7-9 (1906)"
    assert text_of(answer) == ROW and answer["correct"]["text"] == ROW
    assert answer["text"].count("<mark>wool</mark>") == 4
    two = pane(ann, "ROW-1", "ROW-2")
    assert two["citation"] == "40 Cong. Rec. 7-9 (1906)" and text_of(two) == "\n\n".join(t for t, _p in JOINED_ROW[2:])
    assert text_of(pane(ann, "LONG-0", "LONG-2")) == JOINED_LONG
    assert text_of(pane(ann, "ROW-0")) == "\n\n".join(t for t, _p in JOINED_ROW[:3])      # one passage, as before
    assert text_of(pane(ann, "ROW-0", "ROW-0")) == text_of(pane(ann, "ROW-0"))


@pytest.mark.parametrize("to", ["LONG-1", "nope", "ROW-0"])
def test_the_pane_refuses_an_end_that_is_not_later_in_the_same_debate(ann, to):
    assert ann.get("/record/pane", params={"p": "ROW-1", "to": to}).status_code == 404


@needs_renderer
def test_a_joined_text_is_placed_on_the_page_it_starts_on(ann):
    answer = pane(ann, "PAGE-0", "PAGE-1", q="governor")
    flat = lambda text: text.replace("\n", " ")  # noqa: E731
    assert text_of(answer) == flat(PANE_FIRST_HALF) + "\n\n" + flat(PANE_SECOND_HALF)
    assert answer["kind"] == "scan" and answer["page"] == 0 and answer["bands"]
    assert answer["continues"] is True and answer["citation"] == "40 Cong. Rec. 30-31 (1906)"
    after = pane(ann, "PAGE-0", "PAGE-1", q="governor", page="1")
    assert after["bands"] and after["marks"] and after["starts_before"] is True


# ---- correcting a joined text -------------------------------------------------------------------

def test_a_correction_of_a_joined_text_goes_to_each_passage_it_touches(ann, record_home):
    fixed = ROW.replace("Mr. ALLEN said", "Mr. ALLAN said").replace("put to the vote", "put to a vote")
    r = save(ann, fixed, "ROW-0", "ROW-2")
    assert r.status_code == 200, r.text
    said = r.json()
    assert said["applied"] is True and said["passages"] == ["ROW-0", "ROW-1", "ROW-2"]
    assert said["message"] == corrections.SAVED_JOINED.format(n=3)
    assert stored(record_home, "ROW-0").endswith("Mr. ALLAN said" + JOINED_ROW[2][0][len("Mr. ALLEN said"):])
    assert stored(record_home, "ROW-1").startswith("Mr. ALLAN said the tariff on wool")
    assert "put to a vote" in stored(record_home, "ROW-2") and "ALLAN" not in stored(record_home, "ROW-2")
    assert text_of(pane(ann, "ROW-0", "ROW-2")) == fixed
    assert pane(ann, "ROW-0", "ROW-2")["corrected"] == "Corrected by ann, Dec. 3, 2026"
    card = cards(ann)["ROW"]
    assert "Corrected by ann, Dec. 3, 2026" in card and len(quotes(card)) == 1


def test_only_the_passages_that_changed_are_recorded(ann, record_home):
    r = save(ann, ROW.replace("put to the vote", "put to a vote"), "ROW-0", "ROW-2")
    assert r.json()["passages"] == ["ROW-2"] and r.json()["message"] == corrections.SAVED
    assert stored(record_home, "ROW-0") == "\n\n".join(t for t, _p in JOINED_ROW[:3])
    page = ann.get("/record/corrections").text
    assert "40 Cong. Rec. 8-9 (1906)" in page and "<ins>a </ins>" in page


def test_a_correction_reaches_the_neighbour_outside_the_joined_text(ann, record_home):
    fixed = "\n\n".join(t for t, _p in JOINED_ROW[:3]).replace("Mr. ALLEN said", "Mr. ALLAN said")
    r = save(ann, fixed + "\n\n" + "\n\n".join(t for t, _p in JOINED_ROW[3:5]), "ROW-0", "ROW-1")
    assert r.json()["passages"] == ["ROW-0", "ROW-1"]
    fixed_end = ROW.replace("Mr. BATES held", "Mr. BATES said")
    r = save(ann, "\n\n".join(fixed_end.split("\n\n")[:5]).replace("ALLEN", "ALLAN"), "ROW-0", "ROW-1")
    assert r.json()["passages"] == ["ROW-1", "ROW-2"]             # ROW-2 opens with the paragraph changed
    assert stored(record_home, "ROW-2").startswith("Mr. BATES said that the wool tariff")


def test_words_taken_out_where_two_passages_meet_leave_the_text_whole(ann, record_home):
    """A long paragraph's passages only touch. A change across the place, and one that changes
    how many words a passage has, must give back exactly what was typed."""
    fixed = JOINED_LONG.replace("mn299. Wool tariff speech two", "mn299; wool tariff speech two") \
        .replace("mn100 mn101 mn102 mn103 mn104 mn105", "mn100").replace("op50 ", "op50 and so forth and so on ")
    r = save(ann, fixed, "LONG-0", "LONG-2")
    assert r.status_code == 200 and r.json()["passages"] == ["LONG-0", "LONG-1"]
    assert text_of(pane(ann, "LONG-0", "LONG-2")) == fixed
    assert stored(record_home, "LONG-0").endswith("mn298 mn299;") and len(stored(record_home, "LONG-0").split()) == 295
    assert stored(record_home, "LONG-1").startswith("wool tariff speech two") and len(stored(record_home, "LONG-1").split()) == 306
    (text,) = quotes(cards(ann)["LONG"])
    assert "\n" not in text                      # still one paragraph, though the passages are other lengths now


def test_a_change_only_where_two_passages_meet_cannot_be_saved(ann):
    r = save(ann, JOINED_LONG.replace("mn299. Wool tariff speech two", "mn299.\n\nWool tariff speech two"), "LONG-0", "LONG-2")
    assert r.status_code == 409 and r.json()["message"] == corrections.record.ONLY_A_JOINT


def test_a_change_where_two_passages_meet_is_named_when_it_is_dropped(ann):
    typed = JOINED_LONG.replace("mn299. Wool tariff speech two", "mn299.\n\nWool tariff speech two").replace("mn7", "mn-seven")
    r = save(ann, typed, "LONG-0", "LONG-2")
    assert r.status_code == 200 and r.json()["passages"] == ["LONG-0"]
    assert r.json()["message"] == corrections.SAVED + corrections.NOT_WHOLE
    assert text_of(pane(ann, "LONG-0", "LONG-2")) == JOINED_LONG.replace("mn7", "mn-seven")


def test_a_joined_correction_needs_the_text_it_was_opened_on(ann):
    ask = pane(ann, "ROW-0", "ROW-2")["correct"]
    assert save(ann, ROW.replace("came up first", "came up second"), "ROW-0", "ROW-2").status_code == 200
    stale = ann.post("/record/correct", data={"p": "ROW-0", "to": "ROW-2", "base": ask["base"], "csrf": ask["csrf"],
                                              "text": ROW.replace("came up first", "came up third")})
    assert stale.status_code == 409 and "changed while you were editing" in stale.json()["message"]
    same = save(ann, ROW.replace("came up first", "came up second"), "ROW-0", "ROW-2")
    assert same.status_code == 409 and same.json()["message"] == "Nothing was changed."
    gone = save(ann, "", "ROW-0", "ROW-2")
    assert gone.status_code == 409


def test_a_joined_correction_can_be_undone_as_one(ann, record_home):
    fixed = ROW.replace("Mr. ALLEN said", "Mr. ALLAN said").replace("put to the vote", "put to a vote")
    assert save(ann, fixed, "ROW-0", "ROW-2").status_code == 200
    page = ann.get("/record/corrections").text
    number = re.search(r'name="number" value="(\d+)"', page).group(1)
    assert post(ann, "/record/corrections/undo", number=number).status_code == 303
    assert text_of(pane(ann, "ROW-0", "ROW-2")) == ROW
    assert "ALLAN" not in stored(record_home, "ROW-1") and "put to the vote" in stored(record_home, "ROW-2")


def test_a_reader_without_permission_gets_no_editor_for_a_joined_text(app):
    bob = signed_in_client(app, "bob")
    assert pane(bob, "ROW-0", "ROW-2")["correct"] is None


# ---- saving a joined text to a project (the saving itself: test_projects) ------------------------

def test_a_joined_text_is_saved_from_the_results_as_one(ann):
    card = cards(ann)["ROW"]
    assert ">Save to project</a>" in card
    assert post(ann, "/record/save", p="ROW-0", to="ROW-2", q="wool tariff", name="Tariff brief").status_code in (200, 303)
    card = cards(ann)["ROW"]
    assert "Saved in Tariff brief" in card and ">Save to project</a>" not in card
    assert ">Save to project</a>" in cards(ann)["LONG"]
    set_settings(ann, search_passages="3", search_join_passages="0")
    assert "Saved in Tariff brief" not in cards(ann)["ROW"]        # its passages one by one are other things to save
    project = re.sub(r"</?mark>", "", ann.get("/record/projects/1").text)
    assert "40 Cong. Rec. 7-9 (1906)" in project and project.count("Mr. ALLEN said the tariff on wool") == 1
