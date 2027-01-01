"""Projects: saving passages, everyone's own, notes, taking out and putting back, corrections and rebuilds."""
import io
import re
import shutil
from html import unescape

import openpyxl
import pytest

from webapp import auth, db, projects
from webapp.app import create_app
from webapp.cli import main as cli
from webapp.testing import (PANE_PAGE, PW, SECRET, AnyTemplateOutlook, add_units, csrf_from, fake_embedder_factory,
                            new_client, pane_pdf, pane_units, post, signed_in_client, wool_unit)

P = "rec-passage"
TEXT = PANE_PAGE.replace("\n", " ")


@pytest.fixture
def app(data_dir, clock, record_home):
    add_units(record_home, pane_units())
    return create_app(data_dir, secret=SECRET, adapter_factory=AnyTemplateOutlook, clock=clock, record_home=record_home,
                      embedder_factory=fake_embedder_factory, page_download=pane_pdf, page_fetch=lambda url: b"")


@pytest.fixture
def ann(app):
    return signed_in_client(app)


def note(c, text, item="1", number=1, **data):
    base = re.search(rf'name="item" value="{item}">\s*<input type="hidden" name="base" value="(\w+)"', page(c, number)).group(1)
    return post(c, f"/record/projects/{number}/note", item=item, note=text, **{"base": base, **data})


def page(c, number=1, query=""):
    r = c.get(f"/record/projects/{number}{query}")
    assert r.status_code == 200, r.text
    return unescape(r.text)


def save(c, name="Tariff brief", p=P, **data):
    r = post(c, "/record/save", p=p, q="wool", **({"name": name} if name else {}), **data)
    assert r.status_code == 200, r.text
    return unescape(r.text)


def button(c, p=P, where="/record/debate/REC-d0"):
    return unescape(re.search(rf'class="save-passage"[^>]*p={p}&amp;[^>]*>([^<]*)</a>', c.get(where).text).group(1))


def test_a_passage_is_saved_to_a_new_project_and_shown_there(ann):
    assert button(ann) == "Save to project"
    assert "Name your first project" in ann.get(f"/record/save?p={P}&q=wool").text
    assert "Saved to Tariff brief." in save(ann)
    assert button(ann) == "Saved in Tariff brief"
    shown = page(ann)
    assert "<h1>Tariff brief</h1>" in shown and "1 passage" in shown and "<mark>wool</mark>" in shown
    assert f'data-passage="{P}"' in shown and "/record/debate/REC-d0?q=wool" in shown
    assert projects.GONE not in shown and projects.DIFFERS not in shown
    listed = ann.get("/record/projects").text
    assert "Tariff brief" in listed and "1 passage<" in listed


def test_saving_twice_keeps_one_and_a_name_in_use_means_that_project(ann):
    save(ann)
    save(ann, " tariff  BRIEF ")
    save(ann, name="", project="1")
    assert page(ann).count("<article") == 1 and ann.get("/record/projects").text.count('class="past"') == 1
    save(ann, "Second")
    assert button(ann) == "Saved in 2 projects"


def test_the_results_and_the_next_ones_say_what_is_saved(rec_many):
    html = rec_many.get("/record/results?q=wool&per=2").text
    first, second = re.findall(r'href="/record/save\?p=([^&]+)&amp;q=wool">Save to project<', html)
    save(rec_many, p=first)
    html = rec_many.get("/record/results?q=wool&per=2").text
    assert html.count("Saved in Tariff brief") == 1 and html.count(">Save to project<") == 1
    assert rec_many.get("/record/more?q=wool&per=2&start=0").text.count("Saved in Tariff brief") == 1


def test_a_project_has_the_line_that_widens_the_page_too(ann, data_dir):
    save(ann)
    html = page(ann)
    assert 0 < html.index('<div id="pane-edge" class="pane-edge" role="separator"') < html.index('<aside id="pane"')
    assert 'data-wide="0"' in html
    conn = db.connect(db.db_path(data_dir))
    db.set_setting(conn, "search_pane_pct", "55")
    conn.close()
    assert 'data-wide="55"' in page(ann)


def test_the_script_gets_only_the_box(ann):
    part = ann.get(f"/record/save?p={P}&q=wool&part=1").text
    assert "<html" not in part and 'data-label="Save to project"' in part
    assert 'data-label="Saved in A &amp; B"' in post(ann, "/record/save", p=P, name="A & B", part="1").text


@pytest.mark.parametrize("name", ["", "   ", "x" * 101])
def test_a_project_needs_a_fitting_name(ann, name):
    for path in ("/record/save", "/record/projects"):
        r = post(ann, path, p=P, name=name)
        assert r.status_code == 400 and 'class="message error"' in r.text
    assert "No projects yet" in ann.get("/record/projects").text


def test_everyone_has_their_own(app, ann):
    save(ann)
    bob = signed_in_client(app, "bob")
    assert button(bob) == "Save to project" and "No projects yet" in bob.get("/record/projects").text
    assert bob.get("/record/projects/1").status_code == bob.get("/record/projects/1/export.xlsx").status_code == 404
    for path, data in (("rename", {"name": "x"}), ("delete", {}), ("note", {"item": "1", "note": "x"}),
                       ("remove", {"item": "1"}), ("put-back", {"item": "1"})):
        assert post(bob, f"/record/projects/1/{path}", **data).status_code == 404
    assert post(bob, "/record/save", p=P, project="1").status_code == 404
    assert post(bob, "/record/unsave", p=P, project="1", item="1").status_code == 404
    save(bob, "Mine")                                     # and an item of ann's isn't reached through a project of bob's
    assert post(bob, "/record/projects/2/note", item="1", note="x").status_code == 404
    assert page(ann).count("<article") == 1 and ">x</textarea>" not in page(ann)


def test_every_change_needs_the_form_token_and_a_sign_in(app, ann):
    save(ann)
    for path in ("/record/save", "/record/unsave", "/record/projects", "/record/projects/1/rename", "/record/projects/1/delete",
                 "/record/projects/1/note", "/record/projects/1/remove", "/record/projects/1/put-back"):
        assert ann.post(path, data={"csrf": "wrong", "p": P, "name": "n", "item": "1", "project": "1"}).status_code == 403
    assert page(ann).count("<article") == 1
    out = new_client(app)
    assert out.get("/record/projects").headers["location"] == "/login"
    assert out.get("/record/projects/1/export.xlsx").status_code == 401


@pytest.mark.parametrize("path", ["/record/projects/9", "/record/projects/x", "/record/projects/%C2%B2",
                                  "/record/save?p=nothing", "/record/save"])
def test_what_is_not_there_is_not_found(ann, path):
    assert ann.get(path).status_code == 404


def test_a_note_is_kept_and_a_long_one_is_given_back(ann):
    save(ann)
    r = note(ann, "\nFirst <b>\r\nsecond ")
    assert r.status_code == 303 and r.headers["location"] == "/record/projects/1#item-1"
    assert "First &lt;b&gt;\nsecond</textarea>" in ann.get("/record/projects/1").text
    assert note(ann, "Third", part="1").json()["message"] == "Note saved."
    long = "y" * 5001
    r = note(ann, long)
    assert r.status_code == 400 and long in r.text and projects.LONG_NOTE in unescape(r.text)
    assert "Third</textarea>" in page(ann)
    biggest = "\U0001F600" * projects.MAX_NOTE            # the longest note fits the site's limit for a form
    assert note(ann, biggest, part="1").status_code == 200


def test_a_note_changed_in_another_window_is_not_written_over(ann):
    save(ann)
    first = note(ann, "Long and careful", part="1").json()["base"]
    assert note(ann, "More", base=first, part="1").status_code == 200      # one window can go on saving
    r = note(ann, "x", base=first, part="1")
    assert r.status_code == 409 and r.json() == {"message": projects.CHANGED}
    r = note(ann, "x", base=first)
    assert r.status_code == 409 and "\nx</textarea>" in r.text
    assert "More</textarea>" in page(ann)
    assert note(ann, "More", base=first).status_code == 303                # the same note again does no harm


def test_the_box_takes_out_every_copy_that_reads_the_same(ann, data_dir):
    save(ann)
    store = projects.Store(data_dir / projects.FILE_NAME)
    copy = {c: getattr(store.items("ann", 1)[0], c) for c in projects._COPIED}
    with store._connect() as conn:                        # two readings that corrections made alike
        conn.execute("INSERT INTO items SELECT 9, project, passage_id, debate_id, source, ordinal, text, citation, heading, day, "
                     "chamber, congress, session, scanned, pdf_url, details_url, query, note, saved_at, removed_at, joined FROM items")
    assert copy["text"] == TEXT and button(ann) == "Saved in Tariff brief"
    post(ann, "/record/unsave", p=P, project="1")
    assert button(ann) == "Save to project" and "<article" not in page(ann)


def test_by_date_follows_the_debate_and_the_order_stays(site_for):
    from datetime import date

    from crecsearch.testing import factories as f
    unit = f.unit("U9", source="CRECB-digital", day=date(1875, 2, 3), edition="bound", chamber="senate", congress=43, session=2, volume=3)
    c = site_for([f.unit_with(unit, [f"wool tariff part {n} of the debate" for n in range(12)])])
    debate = re.search(r"/record/debate/([^?\"]+)", c.get("/record/results?q=wool").text).group(1)
    ids = re.findall(r"/record/save\?p=([^&]+)&", c.get(f"/record/debate/{debate}").text)
    for p in ids[::-1]:
        save(c, p=p)
    assert re.findall(r"part</mark> (\d+)|part (\d+)", page(c, query="?order=date")) == [("", str(n)) for n in range(12)]
    r = post(c, "/record/projects/1/remove", item="1", order="date")
    assert r.headers["location"] == "/record/projects/1?order=date&removed=1"
    assert post(c, "/record/projects/1/put-back", item="1", order="date").headers["location"] == "/record/projects/1?order=date#item-1"
    assert post(c, "/record/projects/1/put-back", item="1", order="x").headers["location"] == "/record/projects/1#item-1"


def test_taking_out_can_be_undone_and_keeps_the_note(app, ann, clock):
    save(ann)
    note(ann, "Mine")
    r = post(ann, "/record/projects/1/remove", item="1")
    shown = page(ann, query=r.headers["location"].split("projects/1")[1])
    assert "Put it back" in shown and "<article" not in shown and button(ann) == "Save to project"
    post(ann, "/record/projects/1/put-back", item="1")
    assert "Mine</textarea>" in page(ann)
    assert "Put it back" not in page(ann, query="?removed=1")
    assert "Removed from Tariff brief." in post(ann, "/record/unsave", p=P, project="1", item="1").text
    save(ann)                                             # saved again: the same item, note and all
    assert "Mine</textarea>" in page(ann)
    post(ann, "/record/projects/1/remove", item="1")
    clock.advance(days=31)
    ann = signed_in_client(app)
    save(ann, p="stat-passage")
    post(ann, "/record/projects/1/remove", item="2")      # a month on, what was taken out is deleted
    assert post(ann, "/record/projects/1/put-back", item="1").status_code == 404
    assert post(ann, "/record/projects/1/put-back", item="2").status_code == 303


def test_rename_and_delete(ann):
    save(ann, "One")
    save(ann, "Two")
    r = post(ann, "/record/projects/1/rename", name="two")
    assert r.status_code == 400 and projects.TAKEN in r.text
    post(ann, "/record/projects/1/rename", name="ONE")
    assert "<h1>ONE</h1>" in page(ann)
    assert post(ann, "/record/projects/1/delete").headers["location"] == "/record/projects"
    assert ann.get("/record/projects/1").status_code == 404 and button(ann) == "Saved in Two"


def correct(c, text):
    ask = c.get("/record/pane", params={"p": P}).json()["correct"]
    assert c.post("/record/correct", data={"p": P, "base": ask["base"], "csrf": ask["csrf"], "text": text}).status_code == 200


def test_a_later_correction_shows_in_the_project_and_its_undo_too(ann, data_dir):
    conn = db.connect(db.db_path(data_dir))
    auth.set_correct(conn, "ann", True)
    conn.close()
    save(ann)
    correct(ann, TEXT + " Zebra.")
    shown = page(ann)
    assert "Zebra." in shown and "Corrected by ann" in shown and projects.DIFFERS not in shown
    assert button(ann) == "Saved in Tariff brief"
    save(ann)
    assert page(ann).count("<article") == 1               # still the same passage
    save(ann, "Second")                                   # saved as corrected
    post(ann, "/record/corrections/undo", number="1")
    for number in (1, 2):
        assert "Zebra." not in page(ann, number) and projects.DIFFERS not in page(ann, number)


def test_a_saved_passage_outlives_the_index(ann, record_home, tmp_path):
    save(ann)
    aside = tmp_path / "aside"
    shutil.move(record_home, aside)
    shown = page(ann)                                     # no index at all: the copy, and nothing said about it
    assert "<mark>wool</mark>" in shown and projects.GONE not in shown and "see-page" not in shown
    add_units(record_home, [wool_unit()])                 # an index without the passage
    shown = page(ann)
    assert "<mark>wool</mark>" in shown and projects.GONE in shown and "see-page" not in shown
    shutil.rmtree(record_home)
    from dataclasses import replace                       # and one that cuts it differently under the same id
    units = [(u, [(d, [replace(p, text="Quite another wool text.") if p.passage_id == P else p for p in ps]) for d, ps in ds])
             for u, ds in pane_units()]
    add_units(record_home, units)
    shown = page(ann)
    assert projects.DIFFERS in shown and "Quite another" not in shown and "/record/debate/REC-d0" in shown
    assert button(ann) == "Save to project"
    save(ann)                                             # the new reading can be saved beside the old one
    assert page(ann).count("<article") == 2 and "Quite another" in page(ann)


def test_order_and_spreadsheet(ann, clock):
    save(ann, p="stat-passage")
    clock.advance(minutes=5)
    save(ann)
    note(ann, "=1+1", item="2")
    cites = lambda text: re.findall(r'class="citation">([^<]+)', text)
    latest, by_date = cites(page(ann)), cites(page(ann, query="?order=date"))
    assert len(latest) == 2 and sorted(latest) == sorted(by_date)
    for query, order in (("", latest), ("?order=date", by_date), ("?order=nonsense", latest)):
        r = ann.get("/record/projects/1/export.xlsx" + query)
        assert "tariff-brief-2026-12-03.xlsx" in r.headers["content-disposition"]
        ws = openpyxl.load_workbook(io.BytesIO(r.content)).active
        rows = [[cell.value for cell in row] for row in ws.iter_rows()]
        assert tuple(rows[0]) == projects.EXPORT_COLUMNS and [r[0] for r in rows[1:]] == [unescape(c) for c in order]
    cell = next(row[6] for row in ws.iter_rows(min_row=2) if row[6].value)
    assert cell.value == "=1+1" and cell.data_type == "s"


# ---- several passages in a row, saved as one joined text ------------------------------------

SHARED = "Mr. Sherman then spoke of the wool duty at some length."
JOINED = ["The first paragraph is about wool.\n\n" + SHARED, SHARED + "\n\nThe third one is about iron and steel.",
          "The third one is about iron and steel.\n\nThe last is about sugar."]


def row_unit(texts=JOINED):
    """A scanned debate whose passages (ids row-0, row-1, ...) each repeat the paragraph before."""
    from dataclasses import replace
    from datetime import date

    from crecsearch.citations import cite
    from crecsearch.testing import factories as f

    u = f.unit("ROW", source="CRECB-scanned", day=date(1875, 2, 3), edition="bound", chamber="senate", scanned=True,
               congress=43, session=2, volume=3)
    u, debates = f.unit_with(u, texts, ["another debate on wool"])
    return u, [(d, [replace(p, passage_id=f"row-{p.ordinal}" if n == 0 else "other", page_start=str(900 + p.ordinal),
                            page_end=str(900 + p.ordinal), citation=cite(u, str(900 + p.ordinal), str(900 + p.ordinal)))
                    for p in ps]) for n, (d, ps) in enumerate(debates)]


@pytest.fixture
def row(site_for, data_dir):
    c = site_for([row_unit()])
    conn = db.connect(db.db_path(data_dir))
    auth.set_correct(conn, "ann", True)
    conn.close()
    return c


def quotes(c, number=1):
    return [re.sub(r"</?mark>", "", q) for q in re.findall(r"<blockquote>(.*?)</blockquote>", page(c, number), re.S)]


def label(c, p, to=""):
    return unescape(re.search(r'data-label="([^"]*)"', c.get("/record/save", params={"p": p, "to": to, "part": "1"}).text).group(1))


WHOLE = JOINED[0] + "\n\nThe third one is about iron and steel.\n\nThe last is about sugar."


def test_passages_in_a_row_are_saved_as_one_text_with_one_citation(row):
    assert WHOLE in unescape(row.get("/record/save?p=row-0&to=row-2").text)
    save(row, p="row-0", to="row-2")
    assert quotes(row) == [WHOLE] and "1 passage<" in page(row)
    assert re.search(r'class="citation">([^<]+)', page(row)).group(1) == "3 Cong. Rec. 900-902 (1875)"
    assert 'data-passage="row-0" data-last="row-2"' in page(row)      # the pane opens the whole of it
    assert label(row, "row-0", "row-2") == "Saved in Tariff brief"
    assert label(row, "row-0") == label(row, "row-0", "row-1") == "Save to project"     # each is a text of its own
    save(row, p="row-0", to="row-2")
    save(row, p="row-0")
    save(row, p="row-1", to="row-1")                      # up to itself: that passage alone
    assert sorted(quotes(row)) == sorted([WHOLE, *JOINED[:2]]) and label(row, "row-1") == "Saved in Tariff brief"
    post(row, "/record/unsave", p="row-0", to="row-2", project="1")
    assert sorted(quotes(row)) == sorted(JOINED[:2])
    ws = openpyxl.load_workbook(io.BytesIO(row.get("/record/projects/1/export.xlsx").content)).active
    assert ws.max_row == 3


@pytest.mark.parametrize("p,to", [("row-1", "row-0"), ("row-0", "other"), ("row-0", "nothing"), ("nothing", "row-1")])
def test_only_a_stretch_of_one_debate_can_be_joined(row, p, to):
    assert row.get("/record/save", params={"p": p, "to": to}).status_code == 404
    assert post(row, "/record/save", p=p, to=to, name="x").status_code == 404
    assert "No projects yet" in row.get("/record/projects").text


def fix(c, passage, before, after):
    ask = c.get("/record/pane", params={"p": passage}).json()["correct"]
    assert before in ask["text"]
    r = c.post("/record/correct", data={"p": passage, "base": ask["base"], "csrf": ask["csrf"], "text": ask["text"].replace(before, after)})
    assert r.status_code == 200, r.text


def test_a_joined_text_follows_corrections_of_any_of_its_passages(row):
    save(row, p="row-0", to="row-2")
    fix(row, "row-2", "sugar", "molasses")
    assert quotes(row) == [WHOLE.replace("sugar", "molasses")]
    fix(row, "row-1", "wool duty", "woolen duty")         # in a paragraph two passages share: once, not twice
    now = WHOLE.replace("sugar", "molasses").replace("wool duty", "woolen duty")
    assert quotes(row) == [now] and "Corrected by ann" in page(row) and projects.DIFFERS not in page(row)
    assert label(row, "row-0", "row-2") == "Saved in Tariff brief"
    save(row, "Second", p="row-0", to="row-2")            # saved as corrected
    for number in ("2", "1"):
        post(row, "/record/corrections/undo", number=number)
    assert quotes(row) == quotes(row, 2) == [WHOLE]


def test_a_joined_text_outlives_the_index(site_for):
    save(site_for([row_unit()]), p="row-0", to="row-2")
    shorter = site_for([row_unit(JOINED[:2])])            # the same site data over another index
    assert quotes(shorter) == [WHOLE] and projects.GONE in page(shorter)
    other = site_for([row_unit([*JOINED[:2], "Cut elsewhere."])])
    assert quotes(other) == [WHOLE] and projects.DIFFERS in page(other)
    assert label(other, "row-0", "row-2") == "Save to project"
    same = site_for([row_unit()])
    assert projects.DIFFERS not in page(same) and label(same, "row-0", "row-2") == "Saved in Tariff brief"


def test_a_file_from_before_joined_texts_still_opens(row, data_dir):
    save(row, p="row-0")
    store = projects.Store(data_dir / projects.FILE_NAME)
    with store._connect() as conn:
        conn.execute("ALTER TABLE items DROP COLUMN joined")
    assert quotes(row) == [JOINED[0]] and label(row, "row-0") == "Saved in Tariff brief"
    save(row, p="row-0", to="row-1")
    assert len(quotes(row)) == 2


def test_removing_an_account_deletes_its_projects(tmp_path, capsys, secret, monkeypatch):
    monkeypatch.setattr("webapp.cli.getpass.getpass", lambda prompt="": PW)
    cli(["--data", str(tmp_path), "add-user", "ann", "--no-totp"])
    store = projects.Store(tmp_path / projects.FILE_NAME)
    store.create("ann", "A", 1.0)
    store.create("bob", "B", 1.0)
    assert cli(["--data", str(tmp_path), "remove-user", "Ann"]) == 0
    assert "1 project(s)" in capsys.readouterr().out
    assert store.projects("ann") == [] and len(store.projects("bob")) == 1
