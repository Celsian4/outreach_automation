"""crecsearch.pdftext: text layer of a PDF, pages separated by form feeds."""
from __future__ import annotations

import socket

import pytest

from crecsearch import pdftext
from tests.crecsearch.fakes import make_pdf


def test_pages_joined_with_form_feed():
    text = pdftext.pdf_text(make_pdf(["Mr. SUMNER rose.", "The bill was read."]))
    parts = text.split("\f")
    assert len(parts) == 2
    assert "Mr. SUMNER rose." in parts[0] and "The bill was read." in parts[1]


def test_page_texts_and_count():
    pages = pdftext.pdf_pages(make_pdf(["one", "two", "three"]))
    assert len(pages) == 3 and "three" in pages[2]


def test_control_characters_stripped_but_newline_tab_formfeed_kept():
    assert pdftext.clean("a\x00b\x07c\td\ne\x1bf\x0bg") == "abc\td\nefg"
    assert pdftext.clean("x\r\ny\rz") == "x\ny\nz"
    assert pdftext.clean("in\fpage") == "inpage"  # only page breaks carry \f


def test_extracted_control_chars_removed():
    text = pdftext.pdf_text(make_pdf(["bell\x07here"]))
    assert "\x07" not in text and "bellhere" in text


@pytest.mark.parametrize("data", [b"", b"not a pdf at all", b"%PDF-1.4\ngarbage"])
def test_unreadable_pdf_raises_clear_error(data):
    with pytest.raises(pdftext.PdfTextError, match="unreadable PDF"):
        pdftext.pdf_text(data)


def test_no_network(monkeypatch):
    def boom(*a, **k):
        raise AssertionError("network used")

    monkeypatch.setattr(socket.socket, "connect", boom)
    assert "hello" in pdftext.pdf_text(make_pdf(["hello"]))


def test_pypdf_declared_for_search_dev_and_image():
    import re
    tomllib = pytest.importorskip("tomllib")  # Python 3.11+
    from pathlib import Path

    root = Path(__file__).resolve().parents[2]
    extras = tomllib.loads((root / "pyproject.toml").read_text())["project"]["optional-dependencies"]
    assert "pypdf" in extras["search"] and "pypdf" in extras["dev"]
    assert re.search(r"^pypdf==[\d.]+$", (root / "deploy" / "requirements.lock").read_text(), re.M)
