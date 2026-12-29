"""Reading a passage's stored link: which PDF page, or which Internet Archive leaf, it names."""
from __future__ import annotations

import pytest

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
