"""The viewer's local web server: one page (viewer.html) and a small JSON API, on 127.0.0.1 only.

Read-only: the index and progress files are opened read-only, raw files are only read, and the
one thing written is the PDF cache (`<home>/viewer-cache`, or --cache).
"""
from __future__ import annotations

import json
import threading
import traceback
from collections import OrderedDict
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from importlib import resources
from pathlib import Path
from urllib.parse import parse_qs, urlparse

from crecsearch.config import Config
from crecsearch.sources import Registry
from crecsearch.viewer.catalog import Catalog
from crecsearch.viewer.pdfcache import PdfCache, RendererMissing, can_render
from crecsearch.viewer.compare import PageKey
from crecsearch.viewer.trace import UnitTrace, WordCheck, trace

__all__ = ["Viewer", "make_server"]

TRACE_CACHE = 8
WORD_LISTS = ("/usr/share/dict/words", "/usr/dict/words")


def load_words(path: str | None) -> set[str]:
    """A word list (one word per line): `path`, else the system's, else none."""
    for p in ([path] if path else list(WORD_LISTS)):
        try:
            return {w.strip().lower() for w in Path(p).read_text(errors="replace").split() if w.strip()}
        except OSError:
            if path:
                raise
    return set()


class Viewer:
    """What the handler serves, apart from HTTP."""

    def __init__(self, catalog: Catalog, registry: Registry, cfg: Config, pdfs: PdfCache,
                 words: set[str] | None = None):
        self.catalog, self.registry, self.cfg, self.pdfs = catalog, registry, cfg, pdfs
        self.words = words or set()
        self._traces: OrderedDict[tuple[str, str], UnitTrace] = OrderedDict()
        self._lock = threading.Lock()

    compare = None  # a Comparer, when the server has one (inspect on a test home)

    def info(self) -> dict:
        return {"home": str(self.catalog.home), "can_render": can_render(),
                "compare": self.compare is not None,
                "word_list": bool(self.words),
                "settings": {k: self.cfg.get(k) for k in ("passage_words", "passage_min_words",
                                                         "passage_max_words", "overlap_paragraphs")}}

    def unit(self, source: str, unit_id: str) -> UnitTrace:
        key = (source, unit_id)
        with self._lock:
            if key in self._traces:
                self._traces.move_to_end(key)
                return self._traces[key]
        where = self.catalog.locate(source, unit_id)
        if where is None:
            raise KeyError(f"no unit {unit_id} in {source}")
        raw = self.catalog.raw(source, where["package_id"], unit_id)
        if raw is None:
            raise KeyError(f"{unit_id}: its raw files are not kept (keep_raw), so there is no "
                           f"text to show")
        t = trace(raw, self.registry.get(source), self.cfg,
                  stored=self.catalog.stored(source, unit_id), check=WordCheck(self.words),
                  stage=where["stage"], error=where["error"])
        with self._lock:
            self._traces[key] = t
            while len(self._traces) > TRACE_CACHE:
                self._traces.popitem(last=False)
        return t


def _page() -> bytes:
    return resources.files("crecsearch.viewer").joinpath("viewer.html").read_bytes()


class _Handler(BaseHTTPRequestHandler):
    viewer: Viewer  # set on the class made by make_server

    def log_message(self, fmt, *args):  # quiet: no line per request
        pass

    def _send(self, code: int, body: bytes, ctype: str, extra: dict | None = None) -> None:
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(body)))
        # images may be kept; the page and the API never (an updated viewer would run old script)
        self.send_header("Cache-Control", "max-age=3600" if ctype.startswith("image/") else "no-store")
        for k, v in (extra or {}).items():
            self.send_header(k, v)
        self.end_headers()
        self.wfile.write(body)

    def _json(self, obj, code: int = 200) -> None:
        self._send(code, json.dumps(obj).encode(), "application/json; charset=utf-8")

    def do_GET(self):  # noqa: N802
        url = urlparse(self.path)
        q = {k: v[-1] for k, v in parse_qs(url.query).items()}
        v = self.viewer
        try:
            if url.path in ("/", "/index.html"):
                return self._send(200, _page(), "text/html; charset=utf-8")
            if url.path == "/api/info":
                return self._json(v.info())
            if url.path == "/api/sources":
                return self._json(v.catalog.sources())
            if url.path == "/api/years":
                return self._json(v.catalog.years(q["source"]))
            if url.path == "/api/packages":
                return self._json(v.catalog.packages(q["source"], int(q["year"])))
            if url.path == "/api/units":
                return self._json(v.catalog.units(q["source"], q["package"]))
            if url.path == "/api/find":
                return self._json(v.catalog.find(q.get("q", "")))
            if url.path == "/api/random":
                return self._json(v.catalog.random(q.get("stage") or None, q.get("source") or None))
            if url.path == "/api/compare":
                cmp = v.compare
                if cmp is None:
                    return self._json({"error": "no compare view: the index has no imported Globe units"}, 404)
                if q.get("key"):
                    key = PageKey.parse(q["key"])
                else:
                    key = cmp.key_of(q["source"], q["unit"], int(q.get("page", 0)))
                    if key is None:
                        key = next(iter(cmp.keys()), None)
                    if key is None:
                        return self._json({"error": "no page with a page number to compare"}, 404)
                return self._json(cmp.compare(key))
            if url.path == "/api/unit":
                return self._json(v.unit(q["source"], q["unit"]).head_json())
            if url.path == "/api/page":
                t = v.unit(q["source"], q["unit"])
                return self._json(t.page_json(int(q.get("page", 0))))
            if url.path in ("/pdf", "/page.png"):
                t = v.unit(q["source"], q["unit"])
                if t.scan == "local":
                    if url.path == "/pdf":
                        path = v.pdfs.local_path(t.unit_id)
                        return self._send(200, path.read_bytes(), "application/pdf")
                    png = v.pdfs.local_png(t.unit_id, int(q.get("page", 0)),
                                           width=max(200, min(2400, int(q.get("width", 1100)))))
                    return self._send(200, png, "image/png")
                if t.scan == "archive" and url.path == "/page.png":
                    data = v.pdfs.leaf_image(t.unit_id, int(q.get("page", 0)))
                    return self._send(200, data, "image/jpeg")
                if t.scan != "pdf" or not t.pdf_url:
                    return self._json({"error": "this unit has no PDF link"}, 404)
                if url.path == "/pdf":
                    return self._send(200, v.pdfs.get(t.pdf_url), "application/pdf")
                png = v.pdfs.page_png(t.pdf_url, int(q.get("page", 0)), width=max(200, min(2400, int(q.get("width", 1100)))))
                return self._send(200, png, "image/png")
            return self._json({"error": "not found"}, 404)
        except RendererMissing as e:
            return self._json({"error": str(e)}, 501)
        except (KeyError, ValueError, IndexError, FileNotFoundError) as e:
            return self._json({"error": str(e).strip("'\"")}, 404)
        except Exception as e:  # shown on the page; the server keeps running
            traceback.print_exc()
            return self._json({"error": f"{type(e).__name__}: {e}"}, 500)


def make_server(viewer: Viewer, port: int = 0, compare=None) -> ThreadingHTTPServer:
    """A server on 127.0.0.1:`port` (0: any free port); `server_address` says which.
    `compare`: a Comparer for the Compare view (imported Globe units)."""
    if compare is not None:
        viewer.compare = compare
    handler = type("Handler", (_Handler,), {"viewer": viewer})
    server = ThreadingHTTPServer(("127.0.0.1", port), handler)
    server.daemon_threads = True
    return server
