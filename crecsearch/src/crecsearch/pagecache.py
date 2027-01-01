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
import time
from dataclasses import dataclass
from pathlib import Path
from typing import Callable
from urllib.parse import urlparse

__all__ = ["PAGE_WIDTH", "PDFIUM", "PageLink", "PdfCache", "RendererMissing", "can_render", "page_link"]

# PDFium is not thread-safe (two threads inside it end the process), and the website answers
# several requests at once: everything that opens a PDF with pypdfium2 holds this lock from
# opening the document until every object made from it is closed.
PDFIUM = threading.RLock()

ALLOWED_HOSTS = {"www.govinfo.gov"}  # public links only: no API key is ever sent
IMAGE_HOSTS = {"archive.org"}        # Internet Archive leaf images (the Globe)
DEFAULT_CACHE_MB = 2000
PAGE_WIDTH = 1100                    # pixels across a drawn page, unless more is asked for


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


def _get(url: str, wait: float | None) -> bytes:
    """What is at `url`. With `wait` (seconds), the whole download gets no longer than that, and a
    server that sends nothing for 20 seconds (or doesn't answer within 10) is given up on sooner;
    without it, each step of the download may take two minutes, as the page inspector always allowed."""
    import httpx

    from crecsearch.govinfo import tls_verify

    if wait is None:
        r = httpx.get(url, timeout=120.0, follow_redirects=True, verify=tls_verify())
        r.raise_for_status()
        return r.content
    until = time.monotonic() + wait
    timeout = httpx.Timeout(min(wait, 10.0), read=min(wait, 20.0))
    with httpx.stream("GET", url, timeout=timeout, follow_redirects=True, verify=tls_verify()) as r:
        r.raise_for_status()
        parts = []
        for part in r.iter_bytes():
            parts.append(part)
            if time.monotonic() > until:
                raise TimeoutError(f"{url} took longer than {wait:g} seconds")
        return b"".join(parts)


def _fetch(url: str, wait: float | None = None) -> bytes:
    return _get(url, wait)


def _download(url: str, wait: float | None = None) -> bytes:
    data = _get(url, wait)
    if not data.startswith(b"%PDF"):
        raise ValueError(f"not a PDF at {url}")
    return data


class PdfCache:
    def __init__(self, folder: Path, *, limit_mb: int = DEFAULT_CACHE_MB,
                 download: Callable[[str], bytes] | None = None,
                 fetch: Callable[[str], bytes] | None = None, local: Path | None = None,
                 wait: float | None = None):
        """`local`: a folder of PDFs named by unit (inspect --pdfs), for imported units.
        `wait`: the longest its own downloads may take, in seconds (None: see `_get`); it can be
        changed at any time."""
        self.folder = Path(folder)
        self.local = Path(local) if local else None
        self.limit = limit_mb * 1024 * 1024
        self.wait = wait
        self.download = download or (lambda url: _download(url, self.wait))
        self.fetch = fetch or (lambda url: _fetch(url, self.wait))
        self._lock = threading.Lock()
        self._turns: dict[Path, list] = {}   # for each file being downloaded: [its lock, how many want it]

    def path(self, url: str) -> Path:
        host = urlparse(url).hostname or ""
        if urlparse(url).scheme != "https" or host not in ALLOWED_HOSTS:
            raise ValueError(f"not a govinfo PDF link: {url}")
        name = hashlib.sha256(url.encode()).hexdigest()[:24] + ".pdf"
        return self.folder / name

    def _leaf(self, ident: str, leaf: int) -> tuple[str, Path]:
        """An Internet Archive leaf's address and where its picture is kept."""
        if not re.fullmatch(r"[A-Za-z0-9][A-Za-z0-9._-]*", ident or "") or leaf < 0:
            raise ValueError(f"not an archive.org item and leaf: {ident!r} {leaf}")
        url = f"https://archive.org/download/{ident}/page/n{leaf}.jpg"
        return url, self.folder / (hashlib.sha256(url.encode()).hexdigest()[:24] + ".jpg")

    def kept(self, url: str) -> bool:
        """Whether the PDF at `url` is in the cache (so `get` will not download)."""
        return self.path(url).is_file()

    def leaf_kept(self, ident: str, leaf: int) -> bool:
        return self._leaf(ident, leaf)[1].is_file()

    def _kept_or(self, path: Path, make: Callable[[], bytes]) -> bytes:
        """The file at `path`; when it isn't there, what `make` downloads, which is then kept.
        Askers of one file take turns, so the first downloads and the rest read what it kept."""
        with self._lock:
            if path.is_file():
                os.utime(path)
                return path.read_bytes()
            turn = self._turns.setdefault(path, [threading.Lock(), 0])
            turn[1] += 1
        try:
            with turn[0]:
                with self._lock:
                    if path.is_file():
                        os.utime(path)
                        return path.read_bytes()
                data = make()
                with self._lock:
                    self.folder.mkdir(parents=True, exist_ok=True)
                    tmp = path.with_suffix(".tmp")
                    tmp.write_bytes(data)
                    os.replace(tmp, path)
                    self._trim(keep=path)
                return data
        finally:
            with self._lock:
                turn[1] -= 1
                if not turn[1]:
                    self._turns.pop(path, None)

    def get(self, url: str) -> bytes:
        """The PDF at `url`, from the cache or downloaded (then kept)."""
        return self._kept_or(self.path(url), lambda: self.download(url))

    def leaf_image(self, ident: str, leaf: int) -> bytes:
        """An Internet Archive item's leaf `leaf` (from 0) as JPEG, cached like the PDFs."""
        url, path = self._leaf(ident, leaf)

        def fetch() -> bytes:
            data = self.fetch(url)
            if not data.startswith(b"\xff\xd8"):
                raise ValueError(f"not a JPEG at {url}")
            return data

        return self._kept_or(path, fetch)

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

    def local_png(self, unit_id: str, page: int, *, width: int = PAGE_WIDTH) -> bytes:
        """Page `page` (from 0) of the local `<unit_id>.pdf` as a PNG."""
        return self._render(str(self.local_path(unit_id)), page, width)

    def page_png(self, url: str, page: int, *, width: int = PAGE_WIDTH) -> bytes:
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

