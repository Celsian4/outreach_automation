"""Page images, for the viewer (`crecsearch inspect`) and the search website: granule PDFs
downloaded from govinfo's public links on first view (no API key), kept in a cache folder of
bounded size (oldest viewed removed first), and pages rendered to PNG with pypdfium2 when it is
installed (`pip install -e "./crecsearch[viewer]"`). Without it the viewer shows the PDF itself in
the browser's own viewer. `page_link` reads which page a passage's stored link names.
"""
from __future__ import annotations

import hashlib
import io
import os
import re
import threading
from dataclasses import dataclass
from pathlib import Path
from typing import Callable
from urllib.parse import urlparse

__all__ = ["PDFIUM", "PageLink", "PdfCache", "RendererMissing", "can_render", "page_link"]

# PDFium is not thread-safe (two threads inside it end the process), and the website answers
# several requests at once: everything that opens a PDF with pypdfium2 holds this lock from
# opening the document until every object made from it is closed.
PDFIUM = threading.RLock()

ALLOWED_HOSTS = {"www.govinfo.gov"}  # public links only: no API key is ever sent
IMAGE_HOSTS = {"archive.org"}        # Internet Archive leaf images (the Globe)
DEFAULT_CACHE_MB = 2000


_ITEM = r"[A-Za-z0-9][A-Za-z0-9._-]*"
_LEAF_PATH = re.compile(rf"/details/({_ITEM})/page/n(\d+)(?:/.*)?")


@dataclass(frozen=True)
class PageLink:
    """The page a passage's stored link names."""
    kind: str        # "pdf": a govinfo PDF; "leaf": an Internet Archive page image
    url: str         # the PDF's address without its fragment ("" for a leaf)
    page: int        # from 0: the PDF page, or the leaf
    ident: str = ""  # the Internet Archive item, for a leaf


def page_link(pdf_url: str) -> PageLink | None:
    """Which page of which PDF (`...pdf#page=3`, pages from 1; no fragment: the first page) or
    which Internet Archive leaf (`.../details/<item>/page/n41/...`) a stored link names. None for
    anything else: only https links to the hosts the cache may fetch from are read."""
    try:
        parts = urlparse(pdf_url or "")
    except ValueError:
        return None
    if parts.scheme != "https":
        return None
    host = parts.hostname or ""
    if host in ALLOWED_HOSTS and parts.path.lower().endswith(".pdf"):
        page = 1
        if parts.fragment:
            m = re.fullmatch(r"page=(\d+)", parts.fragment)
            if not m or int(m.group(1)) < 1:
                return None
            page = int(m.group(1))
        return PageLink("pdf", pdf_url.split("#", 1)[0], page - 1)
    if host in IMAGE_HOSTS:
        m = _LEAF_PATH.fullmatch(parts.path)
        if m and ".." not in m.group(1):
            return PageLink("leaf", "", int(m.group(2)), m.group(1))
    return None


class RendererMissing(RuntimeError):
    """pypdfium2 (or pillow) is not installed."""


def can_render() -> bool:
    try:
        import pypdfium2  # noqa: F401
        import PIL  # noqa: F401
    except ImportError:
        return False
    return True


def _fetch(url: str) -> bytes:
    import httpx

    from crecsearch.govinfo import tls_verify

    r = httpx.get(url, timeout=120.0, follow_redirects=True, verify=tls_verify())
    r.raise_for_status()
    return r.content


def _download(url: str) -> bytes:
    import httpx

    from crecsearch.govinfo import tls_verify

    r = httpx.get(url, timeout=120.0, follow_redirects=True, verify=tls_verify())
    r.raise_for_status()
    if not r.content.startswith(b"%PDF"):
        raise ValueError(f"not a PDF at {url}")
    return r.content


class PdfCache:
    def __init__(self, folder: Path, *, limit_mb: int = DEFAULT_CACHE_MB,
                 download: Callable[[str], bytes] = _download,
                 fetch: Callable[[str], bytes] = _fetch, local: Path | None = None):
        """`local`: a folder of PDFs named by unit (inspect --pdfs), for imported units."""
        self.folder = Path(folder)
        self.local = Path(local) if local else None
        self.limit = limit_mb * 1024 * 1024
        self.download = download
        self.fetch = fetch
        self._lock = threading.Lock()

    def path(self, url: str) -> Path:
        host = urlparse(url).hostname or ""
        if urlparse(url).scheme != "https" or host not in ALLOWED_HOSTS:
            raise ValueError(f"not a govinfo PDF link: {url}")
        name = hashlib.sha256(url.encode()).hexdigest()[:24] + ".pdf"
        return self.folder / name

    def get(self, url: str) -> bytes:
        """The PDF at `url`, from the cache or downloaded (then kept)."""
        path = self.path(url)
        with self._lock:
            if path.is_file():
                os.utime(path)
                return path.read_bytes()
        data = self.download(url)
        with self._lock:
            self.folder.mkdir(parents=True, exist_ok=True)
            tmp = path.with_suffix(".tmp")
            tmp.write_bytes(data)
            os.replace(tmp, path)
            self._trim(keep=path)
        return data

    def leaf_image(self, ident: str, leaf: int) -> bytes:
        """An Internet Archive item's leaf `leaf` (from 0) as JPEG, cached like the PDFs."""
        if not re.fullmatch(r"[A-Za-z0-9][A-Za-z0-9._-]*", ident or "") or leaf < 0:
            raise ValueError(f"not an archive.org item and leaf: {ident!r} {leaf}")
        url = f"https://archive.org/download/{ident}/page/n{leaf}.jpg"
        path = self.folder / (hashlib.sha256(url.encode()).hexdigest()[:24] + ".jpg")
        with self._lock:
            if path.is_file():
                os.utime(path)
                return path.read_bytes()
        data = self.fetch(url)
        if not data.startswith(b"\xff\xd8"):
            raise ValueError(f"not a JPEG at {url}")
        with self._lock:
            self.folder.mkdir(parents=True, exist_ok=True)
            tmp = path.with_suffix(".tmp")
            tmp.write_bytes(data)
            os.replace(tmp, path)
            self._trim(keep=path)
        return data

    def _trim(self, keep: Path) -> None:
        files = sorted([*self.folder.glob("*.pdf"), *self.folder.glob("*.jpg")],
                       key=lambda p: p.stat().st_mtime)
        total = sum(p.stat().st_size for p in files)
        for p in files:
            if total <= self.limit:
                break
            if p == keep:
                continue
            total -= p.stat().st_size
            p.unlink(missing_ok=True)

    def local_path(self, unit_id: str) -> Path:
        """`<unit_id>.pdf` in the local folder; nothing outside it."""
        if self.local is None:
            raise ValueError("no folder of PDFs: start inspect with --pdfs DIR")
        if not re.fullmatch(r"[A-Za-z0-9][A-Za-z0-9._-]*", unit_id or "") or ".." in unit_id:
            raise ValueError(f"not a PDF name: {unit_id!r}")
        path = self.local / f"{unit_id}.pdf"
        if not path.is_file():
            raise FileNotFoundError(f"{unit_id}.pdf is not in {self.local}")
        return path

    def local_png(self, unit_id: str, page: int, *, width: int = 1100) -> bytes:
        """Page `page` (from 0) of the local `<unit_id>.pdf` as a PNG."""
        return self._render(str(self.local_path(unit_id)), page, width)

    def page_png(self, url: str, page: int, *, width: int = 1100) -> bytes:
        """PDF page `page` (from 0) as a PNG about `width` pixels wide."""
        return self._render(self.get(url), page, width)

    def _render(self, data, page: int, width: int) -> bytes:
        if not can_render():
            raise RendererMissing("pypdfium2 and pillow are needed to draw pages: "
                                  "pip install -e \"./crecsearch[viewer]\"")
        import pypdfium2 as pdfium

        with PDFIUM:
            doc = pdfium.PdfDocument(data)
            try:
                if not 0 <= page < len(doc):
                    raise IndexError(f"page {page + 1} of a {len(doc)}-page PDF")
                pg = doc[page]
                try:
                    scale = width / max(1.0, pg.get_width())
                    bitmap = pg.render(scale=scale, grayscale=True)
                    try:
                        img = bitmap.to_pil().copy()  # its own pixels: the bitmap is closed here, not by a later clean-up
                    finally:
                        bitmap.close()
                finally:
                    pg.close()
            finally:
                doc.close()
        buf = io.BytesIO()
        img.save(buf, format="PNG")
        return buf.getvalue()

