"""See it on the page: the pane's answer for a passage (the page picture and where the passage
sits on it) and the picture itself. No network: the downloads are stand-ins that count their calls."""
import pytest

from crecsearch.pagecache import can_render
from webapp import db, pagepane
from webapp.app import create_app
from webapp.testing import (JPEG, PANE_BAD_LINKS, PANE_LEAF, PANE_PDF, PANE_STATUTE, SECRET,
                            AnyTemplateOutlook, add_units, fake_embedder_factory, new_client, pane_pdf, pane_units,
                            signed_in_client)

needs_renderer = pytest.mark.skipif(not can_render(), reason="needs pypdfium2 and pillow")
UNPLACED = "Couldn't place this passage on the page."
NO_IMAGE = "The page image couldn't be loaded, so here is the text."
KEYS = {"kind", "citation", "pdf_url", "text", "page", "pages", "image", "bands", "marks", "note",
        "starts_before", "continues", "scanned", "pending", "corrected", "correct", "widths"}


@pytest.fixture
def downloads():
    """Every address asked of GovInfo or the Internet Archive."""
    return []


def _pane(data_dir, clock, record_home, download, fetch, **kw):
    add_units(record_home, pane_units())
    app = create_app(data_dir, secret=SECRET, adapter_factory=AnyTemplateOutlook, clock=clock, record_home=record_home,
                     embedder_factory=fake_embedder_factory, page_download=download, page_fetch=fetch, **kw)
    client = signed_in_client(app)

    def ask(passage, **params):
        r = client.get("/record/pane", params={"p": passage, **params})
        assert r.status_code == 200, r.text
        assert r.headers["cache-control"] == "no-store"
        return r.json()

    ask.client = client
    ask.app = app
    return ask


@pytest.fixture
def pane(data_dir, clock, record_home, downloads):
    def download(url):
        downloads.append(url)
        return pane_pdf(url)

    def fetch(url):
        downloads.append(url)
        return JPEG

    return _pane(data_dir, clock, record_home, download, fetch)


@pytest.fixture
def pane_failing(data_dir, clock, record_home, downloads):
    def down(url):
        downloads.append(url)
        raise OSError("no route to host")

    return _pane(data_dir, clock, record_home, down, down)


@needs_renderer
def test_a_bound_record_passage_is_placed_on_its_page(pane, downloads):
    j = pane("rec-passage", q="wool")
    assert set(j) == KEYS
    assert j["kind"] == "scan" and j["page"] == 1 and j["pages"] == 2 and j["note"] is None
    assert j["bands"] and j["marks"] and all(0 <= v <= 1 for box in j["bands"] + j["marks"] for v in box)
    assert len(j["bands"]) == 3 and len(j["marks"]) == 2          # three printed lines; "wool" twice
    assert j["image"] == "/record/page.png?p=rec-passage&page=1" and "<mark>wool</mark>" in j["text"]
    assert j["citation"] == "3 Cong. Rec. 5 (1875)" and j["pdf_url"] == PANE_PDF + "#page=2" and j["scanned"] is True
    assert j["starts_before"] is False and j["continues"] is False
    png = pane.client.get(j["image"])
    assert png.content.startswith(b"\x89PNG") and png.headers["cache-control"] == "private, max-age=86400"
    assert png.headers["content-type"] == "image/png"
    assert downloads == [PANE_PDF]                                 # fetched once, then from the cache


@needs_renderer
def test_a_passage_that_cannot_be_placed_gets_the_page_and_a_note(pane):      # the PDF's text differs
    j = pane("rec-other")
    assert j["kind"] == "scan" and j["bands"] == [] and j["marks"] == [] and j["note"] == UNPLACED
    assert j["image"] == "/record/page.png?p=rec-other&page=1"


@needs_renderer
def test_another_page_of_the_same_pdf(pane):
    first = pane("rec-passage", page="0")
    assert first["page"] == 0 and first["kind"] == "scan" and first["bands"] == [] and first["note"] == UNPLACED
    past = pane("rec-passage", page="9")
    assert past["kind"] == "text" and past["image"] is None and past["note"] == NO_IMAGE
    assert pane("rec-passage", page="x")["page"] == 1 and pane("rec-passage", page="-1")["page"] == 1


@needs_renderer
def test_a_link_with_no_page_shows_the_first_page(pane):
    j = pane("rec-first")
    assert j["kind"] == "scan" and j["page"] == 0 and j["bands"] and j["note"] is None


@needs_renderer
def test_a_passage_that_runs_over_two_pages_says_so_on_each(pane):
    here = pane("rec-split")
    assert here["page"] == 0 and here["bands"] and here["continues"] is True and here["starts_before"] is False
    assert here["note"] == "This passage continues on the next page."
    there = pane("rec-split", page="1")
    assert there["bands"] and there["starts_before"] is True and there["continues"] is False
    assert there["note"] == "This passage starts on the page before."


def test_a_globe_passage_shows_its_page_image_without_a_highlight(pane, downloads):
    j = pane("globe-passage", q="wool tariff")
    assert set(j) == KEYS
    assert j["kind"] == "image" and j["bands"] == [] and j["marks"] == [] and j["page"] == 7 and j["pages"] is None
    assert j["note"] == "This source's pages are shown without a highlight."
    assert j["image"] == "/record/page.png?p=globe-passage&page=7" and j["pdf_url"] == PANE_LEAF
    assert "<mark>wool</mark>" in j["text"] and "<mark>tariff</mark>" in j["text"] and j["scanned"] is True
    picture = pane.client.get(j["image"])
    assert picture.content == JPEG and picture.headers["content-type"] == "image/jpeg"
    assert picture.headers["cache-control"] == "private, max-age=86400"
    assert downloads == ["https://archive.org/download/item_1/page/n7.jpg"]


def test_the_next_scan_of_a_globe_item_can_be_asked_for(pane, downloads):
    j = pane("globe-passage", page="8")
    assert j["kind"] == "image" and j["page"] == 8 and j["image"] == "/record/page.png?p=globe-passage&page=8"
    assert pane.client.get(j["image"]).content == JPEG
    assert downloads == ["https://archive.org/download/item_1/page/n8.jpg"]


def test_a_statute_shows_text_and_its_link(pane, downloads):
    j = pane("stat-passage", q="wool")
    assert set(j) == KEYS
    assert j["kind"] == "text" and j["image"] is None and j["note"] is None and j["pdf_url"] == PANE_STATUTE
    assert j["page"] is None and j["pages"] is None and j["bands"] == [] and j["scanned"] is False
    assert "<mark>wool</mark>" in j["text"] and downloads == []
    assert pane.client.get("/record/page.png", params={"p": "stat-passage", "page": "0"}).status_code == 404
    assert downloads == []


def test_no_renderer_means_text(pane, downloads, monkeypatch):
    monkeypatch.setattr(pagepane, "can_render", lambda: False)
    j = pane("rec-passage")
    assert j["kind"] == "text" and j["note"] is None and j["image"] is None and downloads == []
    assert pane.client.get("/record/page.png", params={"p": "rec-passage", "page": "1"}).status_code == 404
    assert pane("globe-passage")["kind"] == "image"     # a picture from the Internet Archive needs no renderer


def test_govinfo_down_means_text_and_a_note_and_search_still_works(pane_failing, downloads, monkeypatch):
    # where page pictures can be drawn (elsewhere nothing is downloaded: test_no_renderer_means_text);
    # the download fails before anything is drawn, so this runs without the drawing library too
    monkeypatch.setattr(pagepane, "can_render", lambda: True)
    j = pane_failing("rec-passage", q="wool")
    assert j["kind"] == "text" and j["note"] == NO_IMAGE and j["image"] is None and "<mark>wool</mark>" in j["text"]
    g = pane_failing("globe-passage")
    assert g["kind"] == "text" and g["note"] == NO_IMAGE
    assert len(downloads) == 2
    assert pane_failing.client.get("/record/page.png", params={"p": "rec-passage", "page": "1"}).status_code == 404
    r = pane_failing.client.get("/record/results", params={"q": "wool duty"})
    assert r.status_code == 200 and 'class="result"' in r.text


@needs_renderer
def test_a_download_that_is_not_a_pdf_means_text_and_a_note(data_dir, clock, record_home):
    ask = _pane(data_dir, clock, record_home, lambda url: b"%PDF-1.4 not really", lambda url: b"<html>")
    assert ask("rec-passage")["note"] == NO_IMAGE and ask("rec-passage")["kind"] == "text"
    assert ask("globe-passage")["note"] == NO_IMAGE and ask("globe-passage")["kind"] == "text"
    assert not list((data_dir / "page-cache").glob("*.pdf"))     # a file that can't be read isn't kept


@pytest.mark.parametrize("passage", sorted(PANE_BAD_LINKS))
def test_only_the_two_hosts_are_ever_fetched(pane, downloads, passage):
    j = pane(passage, q="wool")
    assert j["kind"] == "text" and j["image"] is None and j["note"] is None and "<mark>wool</mark>" in j["text"]
    assert pane.client.get("/record/page.png", params={"p": passage, "page": "1"}).status_code == 404
    assert downloads == []
    link = PANE_BAD_LINKS[passage]
    assert j["pdf_url"] == (link if link.startswith("https://") else None)   # never a link the page shouldn't offer


@needs_renderer
def test_the_page_cache_is_in_the_site_folder_not_the_index(pane, data_dir, record_home):
    before = sorted(p.relative_to(record_home).as_posix() for p in record_home.rglob("*"))
    pane("rec-passage")
    pane("globe-passage")
    kept = sorted(p.suffix for p in (data_dir / "page-cache").iterdir())
    assert kept == [".jpg", ".pdf"]
    assert sorted(p.relative_to(record_home).as_posix() for p in record_home.rglob("*")) == before


@needs_renderer
def test_the_page_cache_keeps_to_its_size_setting(data_dir, clock, record_home):
    from crecsearch.testing.fakes import make_pdf

    big = make_pdf(["x " * 350_000, "page two"])         # about 0.7 MB each
    ask = _pane(data_dir, clock, record_home, lambda url: big, lambda url: JPEG)
    conn = db.connect(db.db_path(data_dir))               # (the Settings page takes 50 MB or more)
    db.set_setting(conn, "search_page_cache_mb", "1")
    conn.close()
    ask("rec-passage")
    ask("rec-split")
    assert len(list((data_dir / "page-cache").glob("*.pdf"))) == 1


def test_text_is_escaped(pane):
    j = pane("rec-tags", q="wool")
    assert "&lt;b&gt;<mark>wool</mark>&lt;/b&gt;" in j["text"] and "&amp;" in j["text"] and "<b>" not in j["text"]


def test_a_long_question_is_cut_not_refused(pane):
    assert pane("stat-passage", q="wool " * 2000)["kind"] == "text"


def test_unknown_passage_is_404(pane, downloads):
    assert pane.client.get("/record/pane", params={"p": "no-such"}).status_code == 404
    assert pane.client.get("/record/pane").status_code == 404
    assert pane.client.get("/record/page.png", params={"p": "no-such", "page": "0"}).status_code == 404
    assert downloads == []


@needs_renderer
def test_a_picture_that_was_not_offered_is_404(pane):
    for page in ("9", "x", "-1", ""):
        assert pane.client.get("/record/page.png", params={"p": "rec-passage", "page": page}).status_code == 404, page


def test_no_index_is_404(rec_empty):
    assert rec_empty.get("/record/pane", params={"p": "x"}).status_code == 404
    assert rec_empty.get("/record/page.png", params={"p": "x", "page": "0"}).status_code == 404


def test_the_pane_needs_sign_in_on_the_server(make_app, indexed):
    c = new_client(make_app(indexed))
    r = c.get("/record/pane", params={"p": "U1-d0-p0"})
    assert r.status_code == 303 and r.headers["location"] == "/login"
    assert c.get("/record/page.png", params={"p": "U1-d0-p0", "page": "0"}).status_code == 401


def test_the_pane_works_in_local_mode(tmp_path, record_home, downloads):
    from fastapi.testclient import TestClient

    add_units(record_home, pane_units())
    app = create_app(tmp_path / "site", secret=SECRET, record_home=record_home, embedder_factory=fake_embedder_factory,
                     local=True, page_download=pane_pdf, page_fetch=lambda url: JPEG)
    c = TestClient(app, base_url="http://127.0.0.1:8766", follow_redirects=False, client=("127.0.0.1", 50000))
    j = c.get("/record/pane", params={"p": "globe-passage"}).json()
    assert j["kind"] == "image" and c.get(j["image"]).content == JPEG
    assert (tmp_path / "site" / "page-cache").is_dir()


def test_results_say_where_each_page_comes_from(pane):
    whole = pane.client.get("/record/debate/REC-d0").text
    assert 'data-passage="rec-passage" data-citation="3 Cong. Rec. 5 (1875)" data-from="GovInfo"' in whole
    assert 'data-passage="bad-host" data-citation="3 Cong. Rec. 11 (1875)">' in whole       # a link the pane won't use
    html = pane.client.get("/record/results", params={"q": "wool tariff duty"}).text
    assert 'data-passage="globe-passage" data-citation="3 Cong. Rec. 5 (1875)" data-from="the Internet Archive"' in html
    statutes = pane.client.get("/record/results", params={"q": "wool tariff duty", "tab": "statutes-at-large"}).text
    assert 'data-passage="stat-passage" data-citation="3 Cong. Rec. 5 (1875)">' in statutes   # text: nothing to fetch


def test_a_stored_link_is_called_what_it_is(pane):
    whole = pane.client.get("/record/debate/REC-d0").text
    assert f'<a href="{PANE_PDF}#page=2" rel="noopener noreferrer">Open the PDF</a>' in whole
    assert '<a href="https://www.govinfo.gov/content/pkg/P/html/G.htm" rel="noopener noreferrer">Open the page</a>' in whole
    html = pane.client.get("/record/results", params={"q": "wool tariff duty"}).text
    assert f'<a href="{PANE_LEAF}" rel="noopener noreferrer">Open the page</a>' in html     # the Internet Archive's page
    assert 'href="http://' not in whole and 'href=""' not in whole                           # only https links are offered


# ---- asked quickly: the text at once, the picture after --------------------------------------

def test_asked_quickly_the_text_comes_at_once_and_names_who_is_being_asked(pane, downloads, monkeypatch):
    monkeypatch.setattr(pagepane, "can_render", lambda: True)
    j = pane("rec-passage", q="wool", quick="1")
    assert set(j) == KEYS and j["kind"] == "text" and j["pending"] == "GovInfo" and j["note"] is None
    assert "<mark>wool</mark>" in j["text"] and j["citation"] == "3 Cong. Rec. 5 (1875)" and j["image"] is None
    assert pane("globe-passage", quick="1")["pending"] == "the Internet Archive"
    assert downloads == []                                         # nothing has been asked of either yet
    for passage in ("stat-passage", "bad-host", "bad-none"):       # no picture is coming: the text is the answer
        j = pane(passage, quick="1")
        assert j["kind"] == "text" and j["pending"] is None, passage
    assert downloads == []


def test_asked_quickly_without_a_renderer_nothing_is_pending(pane, downloads, monkeypatch):
    monkeypatch.setattr(pagepane, "can_render", lambda: False)
    j = pane("rec-passage", quick="1")
    assert j["kind"] == "text" and j["pending"] is None and downloads == []
    assert pane("globe-passage", quick="1")["pending"] == "the Internet Archive"     # a picture needs no renderer


@needs_renderer
def test_asked_quickly_a_page_already_kept_is_the_whole_answer(pane, downloads):
    whole = pane("rec-passage", q="wool")
    assert whole["kind"] == "scan" and whole["pending"] is None and downloads == [PANE_PDF]
    assert pane("rec-passage", q="wool", quick="1") == whole
    assert pane("rec-other", quick="1")["kind"] == "scan"          # another passage of the same PDF
    assert pane("rec-passage", quick="1", page="0")["page"] == 0   # and another page of it
    assert downloads == [PANE_PDF]
    assert pane("globe-passage", quick="1", page="9")["pending"] == "the Internet Archive"   # a leaf not kept
    image = pane("globe-passage")
    assert image["kind"] == "image" and image["pending"] is None and len(downloads) == 2
    assert pane("globe-passage", quick="1") == image and len(downloads) == 2


def test_the_wait_setting_reaches_the_page_downloads(pane, data_dir, monkeypatch):
    monkeypatch.setattr(pagepane, "can_render", lambda: True)
    pane("rec-passage", quick="1")
    assert pane.app.state.pane.cache.wait == 120                   # the default, in seconds
    conn = db.connect(db.db_path(data_dir))
    db.set_setting(conn, "search_page_wait_s", "15")
    conn.close()
    pane("rec-passage", quick="1")
    assert pane.app.state.pane.cache.wait == 15


def test_page_downloads_of_the_site_itself_keep_to_the_wait(data_dir, clock, record_home, monkeypatch):
    # with no stand-ins given, the pane's cache makes its own downloads, which keep to its wait
    import crecsearch.pagecache as pc

    seen = []
    monkeypatch.setattr(pc, "_get", lambda url, wait: seen.append((url, wait)) or b"%PDF-1.4 x")
    monkeypatch.setattr(pagepane, "can_render", lambda: True)
    ask = _pane(data_dir, clock, record_home, None, None)
    conn = db.connect(db.db_path(data_dir))
    db.set_setting(conn, "search_page_wait_s", "15")
    conn.close()
    ask("globe-passage", quick="1")                                # reads the setting; downloads nothing
    assert seen == []
    assert ask.app.state.pane.cache.download(PANE_PDF) == b"%PDF-1.4 x" and seen == [(PANE_PDF, 15)]


# ---- a wider pane gets a sharper picture ------------------------------------------------------
def _across(client, address):
    """How many pixels across the picture at `address` is, to the nearest ten: the renderer rounds
    a page up to whole pixels, so 1,650 asked can be 1,651 drawn. None when the site has none."""
    import io

    from PIL import Image

    r = client.get(address)
    if r.status_code != 200:
        assert r.status_code == 404, r.text
        return None
    assert r.headers["content-type"] == "image/png" and r.headers["cache-control"] == "private, max-age=86400"
    return round(Image.open(io.BytesIO(r.content)).width, -1)


@needs_renderer
def test_a_page_can_be_asked_for_sharper_in_the_widths_the_pane_was_told(pane, downloads):
    j = pane("rec-passage")
    assert j["widths"] == [1100, 1650, 2200]                       # the standard picture, then up to the setting
    assert _across(pane.client, j["image"]) == 1100                # asked plainly: as before
    assert [_across(pane.client, f"{j['image']}&w={w}") for w in j["widths"]] == [1100, 1650, 2200]
    assert downloads == [PANE_PDF]                                 # the same kept PDF, drawn larger


@needs_renderer
def test_a_width_that_was_not_offered_is_404(pane):
    j = pane("rec-passage")
    for w in ("1099", "1651", "2750", "4400", "99999999", "-1100", "0", "x", "1100.0", " 1650"):
        assert _across(pane.client, f"{j['image']}&w={w}") is None, w


@needs_renderer
def test_the_sharpest_picture_is_a_setting(pane, data_dir):
    conn = db.connect(db.db_path(data_dir))
    db.set_setting(conn, "search_page_sharp_px", "3000")           # between two steps: the step below
    conn.close()
    j = pane("rec-passage")
    assert j["widths"] == [1100, 1650, 2200, 2750]
    assert _across(pane.client, j["image"] + "&w=2750") == 2750
    assert _across(pane.client, j["image"] + "&w=3300") is None
    conn = db.connect(db.db_path(data_dir))
    db.set_setting(conn, "search_page_sharp_px", "1100")           # no sharper than the standard picture
    conn.close()
    assert pane("rec-passage")["widths"] == [1100]
    assert _across(pane.client, j["image"] + "&w=1650") is None


def test_pictures_the_site_does_not_draw_come_in_one_size(pane):
    globe = pane("globe-passage")
    assert globe["kind"] == "image" and globe["widths"] == []      # the Internet Archive's own picture
    assert pane.client.get(globe["image"]).status_code == 200
    assert pane.client.get(globe["image"] + "&w=1650").status_code == 404
    assert pane("stat-passage")["widths"] == []                    # text only


def test_no_widths_are_offered_before_the_page_is_there(pane, monkeypatch):
    monkeypatch.setattr(pagepane, "can_render", lambda: True)
    waiting = pane("rec-passage", quick="1")
    assert waiting["pending"] == "GovInfo" and waiting["widths"] == []
