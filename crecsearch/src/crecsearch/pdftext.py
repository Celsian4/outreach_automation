"""Text layer of a PDF (pre-2000 bound Record granules have no htm/txt on govinfo).

Uses pypdf (pure Python); no network. Pages are joined with a form feed so splitters can see
page breaks; a form feed inside a page's text is removed, so every "\\f" is a page break.
"""
from __future__ import annotations

import io
import re

# C0 control characters except \t (09), \n (0a) and \f (0c, the page separator)
_C0 = re.compile(r"[\x00-\x08\x0b\x0e-\x1f]")


class PdfTextError(ValueError):
    """The bytes are not a PDF pypdf can read."""


def clean(text: str) -> str:
    """Line ends to \\n, C0 control characters (and in-page form feeds) removed."""
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    return _C0.sub("", text).replace("\f", "")


def pdf_pages(data: bytes) -> list[str]:
    """The cleaned text of each page; PdfTextError if the PDF can't be read."""
    from pypdf import PdfReader

    if not data:
        raise PdfTextError("unreadable PDF: no bytes")
    try:
        reader = PdfReader(io.BytesIO(data))
        if reader.is_encrypted:
            reader.decrypt("")
        return [clean(page.extract_text() or "") for page in reader.pages]
    except PdfTextError:
        raise
    except Exception as e:  # pypdf raises many types for damaged files
        raise PdfTextError(f"unreadable PDF: {type(e).__name__}: {e}") from e


def pdf_text(data: bytes) -> str:
    """The PDF's text layer, pages joined with "\\f"."""
    return "\f".join(pdf_pages(data))


# ---- in a worker process (crecsearch.pdfpool) ------------------------------------------------
# Top-level so a spawned process unpickles them by reference, importing this module (and
# pypdf) alone: never the indexer, torch or numpy.
def worker_init() -> None:
    """A pool process ignores Ctrl+C: the terminal sends it to the whole process group, and the
    first press is the parent's pause (it shuts the pool down itself)."""
    import signal

    signal.signal(signal.SIGINT, signal.SIG_IGN)


def worker_text(data: bytes) -> tuple[int, str]:
    """`pdf_text` in a pool process: (the process id, the text)."""
    import os

    return os.getpid(), pdf_text(data)
