"""Reading a passage's stored link: which PDF page, or which Internet Archive leaf, it names."""
from __future__ import annotations

import threading
import time

import httpx
import pytest

from crecsearch import pagecache
from crecsearch.pagecache import PageLink, PdfCache, can_render, page_link  # noqa: F401 (the moved names)

PDF = "https://www.govinfo.gov/content/pkg/P/pdf/G.pdf"


@pytest.mark.parametrize("url, want", [
    (PDF + "#page=3", PageLink("pdf", PDF, 2)),
    (PDF, PageLink("pdf", PDF, 0)),
    ("https://archive.org/details/some_item-1/page/n41/mode/1up", PageLink("leaf", "", 41, "some_item-1")),
    ("https://archive.org/details/some_item-1/page/n0", PageLink("leaf", "", 0, "some_item-1")),
    ("http://www.govinfo.gov/content/pkg/P/pdf/G.pdf", None),
    ("https://example.org/x.pdf#page=2", None),
    ("https://www.govinfo.gov.evil.example/x.pdf", None),
    (PDF + "#page=0", None),
    (PDF + "#page=x", None),
    (PDF + "#page=-2", None),
    ("https://www.govinfo.gov/app/details/P/G", None),
    ("https://archive.org/details/some_item-1", None),
    ("https://archive.org/details/../etc/page/n3", None),
    ("http://archive.org/details/some_item-1/page/n41/mode/1up", None),
    ("not a link", None),
    ("", None),
])
def test_page_link(url, want):
    assert page_link(url) == want


def test_a_pdf_link_is_one_the_cache_will_fetch(tmp_path):
    link = page_link(PDF + "#page=3")
    assert PdfCache(tmp_path).path(link.url).suffix == ".pdf"


# ---- PDFium is not thread-safe: one thread at a time ------------------------------------------

@pytest.mark.skipif(not can_render(), reason="needs pypdfium2 and pillow")
def test_only_one_thread_is_ever_inside_pdfium(tmp_path, monkeypatch):
    """The website answers several requests at once, and PDFium crashes the whole process when
    two threads are inside it together: drawing a page, counting pages and reading word
    positions must take turns. (A stand-in document counts who is inside; the real library is
    not entered, so a miss fails this test instead of ending the test run.)"""
    import threading
    import time

    import pypdfium2
    from PIL import Image

    from crecsearch import locate

    inside = {"now": 0, "most": 0, "opened": 0, "closed": 0}
    count = threading.Lock()

    class Bitmap:
        def to_pil(self):
            return Image.new("L", (2, 2))

        def close(self):
            pass

    class TextPage:
        def count_chars(self):
            time.sleep(0.005)
            return 0

        def close(self):
            pass

    class Page:
        def get_width(self):
            return 100.0

        def get_height(self):
            return 100.0

        def get_bbox(self):
            return (0.0, 0.0, 100.0, 100.0)

        def get_rotation(self):
            return 0

        def render(self, **kw):
            time.sleep(0.005)
            return Bitmap()

        def get_textpage(self):
            return TextPage()

        def close(self):
            pass

    class Document:
        def __init__(self, data):
            with count:
                inside["now"] += 1
                inside["opened"] += 1
                inside["most"] = max(inside["most"], inside["now"])
            time.sleep(0.005)

        def __len__(self):
            return 1

        def __getitem__(self, n):
            return Page()

        def close(self):
            with count:
                inside["now"] -= 1
                inside["closed"] += 1

    monkeypatch.setattr(pypdfium2, "PdfDocument", Document)
    cache = PdfCache(tmp_path)
    jobs = [lambda: cache._render(b"%PDF-1.4", 0, 200), lambda: locate.page_count(b"%PDF-1.4"),
            lambda: locate.page_words(b"%PDF-1.4", 0)]
    errors = []

    def work(n):
        try:
            for i in range(6):
                jobs[(n + i) % 3]()
        except Exception as exc:  # noqa: BLE001
            errors.append(exc)

    threads = [threading.Thread(target=work, args=(n,)) for n in range(6)]
    for t in threads:
        t.start()
    for t in threads:
        t.join(30)
    assert not errors and inside["opened"] == 36 and inside["closed"] == 36
    assert inside["most"] == 1


# ---- downloads: kept to a wait, and one at a time for each file ---------------------------------

@pytest.fixture
def slow_site(monkeypatch):
    """A web server on this machine. /quick sends a small PDF at once; /trickle sends a PDF's first
    bytes and then one byte every 20 ms; /silent sends the headers and nothing more. The slow two
    hang up after 3 seconds, so a download with no wait ends too."""
    import http.server

    stop = threading.Event()

    class Handler(http.server.BaseHTTPRequestHandler):
        def log_message(self, *args):
            pass

        def do_GET(self):
            self.send_response(200)
            self.send_header("Content-Type", "application/pdf")
            if self.path == "/quick":
                self.send_header("Content-Length", str(len(SMALL)))
                self.end_headers()
                self.wfile.write(SMALL)
                return
            self.end_headers()
            try:
                if self.path == "/trickle":
                    self.wfile.write(b"%PDF-1.4")
                self.wfile.flush()
                until = time.monotonic() + 3
                while time.monotonic() < until and not stop.wait(0.02):
                    if self.path == "/trickle":
                        self.wfile.write(b"x")
                        self.wfile.flush()
            except OSError:
                pass                                   # the asker hung up

    server = http.server.ThreadingHTTPServer(("127.0.0.1", 0), Handler)
    server.daemon_threads = True
    threading.Thread(target=server.serve_forever, daemon=True).start()
    for name in ("NO_PROXY", "no_proxy"):
        monkeypatch.setenv(name, "127.0.0.1")
    yield f"http://127.0.0.1:{server.server_port}"
    stop.set()
    server.shutdown()
    server.server_close()


SMALL = b"%PDF-1.4 small"
GAVE_UP = (TimeoutError, httpx.TimeoutException)


@pytest.mark.parametrize("path", ["/trickle", "/silent"])
@pytest.mark.parametrize("ask", [pagecache._download, pagecache._fetch])
def test_a_download_gives_up_when_its_wait_is_over(slow_site, path, ask):
    started = time.monotonic()
    with pytest.raises(GAVE_UP):
        ask(slow_site + path, 0.3)
    assert time.monotonic() - started < 2


def test_a_download_within_its_wait_arrives_whole(slow_site):
    assert pagecache._download(slow_site + "/quick", 5) == SMALL
    assert pagecache._fetch(slow_site + "/quick", 5) == SMALL
    assert pagecache._download(slow_site + "/quick") == SMALL      # and with no wait named, as before


def test_a_cache_with_a_wait_keeps_its_downloads_to_it(tmp_path, slow_site):
    cache = PdfCache(tmp_path, wait=0.3)
    for ask in (cache.download, cache.fetch):
        started = time.monotonic()
        with pytest.raises(GAVE_UP):
            ask(slow_site + "/trickle")
        assert time.monotonic() - started < 2
    cache.wait = 5                                                 # the website changes it with its setting
    assert cache.download(slow_site + "/quick") == SMALL
    assert PdfCache(tmp_path).wait is None


def test_askers_of_one_file_share_one_download(tmp_path):
    started, release, calls = threading.Event(), threading.Event(), []

    def download(url):
        calls.append(url)
        if url.endswith("G.pdf"):
            started.set()
            assert release.wait(10)
        return b"%PDF-1.4 " + url[-5:].encode()

    cache = PdfCache(tmp_path, download=download, fetch=lambda url: calls.append(url) or b"\xff\xd8 leaf")
    slow, other = "https://www.govinfo.gov/content/pkg/P/pdf/G.pdf", "https://www.govinfo.gov/content/pkg/P/pdf/H.pdf"
    got = []
    askers = [threading.Thread(target=lambda: got.append(cache.get(slow))) for _ in range(3)]
    askers[0].start()
    assert started.wait(5)
    for asker in askers[1:]:
        asker.start()
    assert cache.get(other) == b"%PDF-1.4 H.pdf"                   # another file is not held up
    assert cache.leaf_image("item_1", 7) == b"\xff\xd8 leaf"
    time.sleep(0.2)                                                # the other two are waiting by now
    release.set()
    for asker in askers:
        asker.join(10)
    assert got == [b"%PDF-1.4 G.pdf"] * 3 and calls.count(slow) == 1
    assert cache.kept(slow) and cache.kept(other) and not cache.kept(slow.replace("G.pdf", "none.pdf"))
    assert cache.leaf_kept("item_1", 7) and not cache.leaf_kept("item_1", 8)


def test_a_failed_download_is_tried_again_by_the_next_asker(tmp_path):
    calls = []

    def download(url):
        calls.append(url)
        if len(calls) == 1:
            raise OSError("no route to host")
        return b"%PDF-1.4 second"

    cache = PdfCache(tmp_path, download=download)
    url = "https://www.govinfo.gov/content/pkg/P/pdf/G.pdf"
    with pytest.raises(OSError):
        cache.get(url)
    assert not cache.kept(url) and cache.get(url) == b"%PDF-1.4 second" and cache.kept(url)
