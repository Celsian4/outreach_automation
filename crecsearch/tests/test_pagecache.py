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
