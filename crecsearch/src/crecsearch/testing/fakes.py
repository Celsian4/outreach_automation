"""Test doubles for crecsearch: no network, no model."""
from __future__ import annotations

import hashlib
import json
import re
from urllib.parse import urlparse

import numpy as np

from crecsearch.govinfo import Response


def ok(obj, status: int = 200) -> Response:
    """A JSON response."""
    return Response(status, {}, json.dumps(obj).encode())


def page(package_ids, next=None, key: str = "packages") -> Response:
    """A listing page; `next` is the offsetMark of the following page."""
    body: dict = {key: [{"packageId": p, "granuleId": p} for p in package_ids]}
    body["nextPage"] = f"https://api.govinfo.gov/x?offsetMark={next}&pageSize=1000" if next else None
    return ok(body)


class FakeTransport:
    """Routes keyed by URL path, or by `path?collection=NAME` for a request with that
    collection (checked first); a list value is consumed one Response per call."""

    def __init__(self, routes: dict):
        self.routes = {k: (list(v) if isinstance(v, list) else v) for k, v in routes.items()}
        self.calls: list[tuple[str, dict, dict]] = []

    def __call__(self, url: str, params: dict, headers: dict | None = None) -> Response:
        self.calls.append((url, dict(params), dict(headers or {})))
        path = urlparse(url).path
        if params.get("collection") and f"{path}?collection={params['collection']}" in self.routes:
            path = f"{path}?collection={params['collection']}"
        if path not in self.routes:
            return Response(404, {}, b"")
        r = self.routes[path]
        if isinstance(r, list):
            if not r:
                raise AssertionError(f"route {path} exhausted")
            return r.pop(0)
        return r


class FakeClock:
    """A clock whose sleep advances it."""

    def __init__(self):
        self.now = 1000.0
        self.sleeps: list[float] = []

    def __call__(self) -> float:
        return self.now

    def sleep(self, s: float) -> None:
        self.sleeps.append(s)
        self.now += s


class FakeEmbedder:
    """Deterministic stand-in for embed.Embedder: each word maps to a fixed random vector
    (seeded by a hash of the word); a text is the normalised sum, so texts sharing words are near."""

    def __init__(self, dims: int = 8):
        self.dims = dims
        self.calls: list[list[str]] = []

    def _word(self, word: str) -> np.ndarray:
        seed = int.from_bytes(hashlib.blake2b(word.encode(), digest_size=8).digest(), "little")
        return np.random.default_rng(seed).standard_normal(self.dims)

    def _one(self, text: str) -> np.ndarray:
        v = np.zeros(self.dims)
        for word in re.findall(r"\w+", text.lower()):
            v += self._word(word)
        n = np.linalg.norm(v)
        return (v / n if n else v).astype(np.float32)

    def documents(self, texts: list[str]) -> np.ndarray:
        self.calls.append(list(texts))
        if not texts:
            return np.zeros((0, self.dims), dtype=np.float32)
        return np.stack([self._one(t) for t in texts])

    def query(self, text: str) -> np.ndarray:
        return self._one(text)


def make_pdf(pages: list[str], *, crop: tuple[float, float, float, float] | None = None, rotate: int = 0) -> bytes:
    """A minimal hand-written PDF of Helvetica text, one text line per "\\n"-separated line of
    each page (no pypdf needed). `crop`: a CropBox (left, bottom, right, top) for every page,
    as scans trimmed after scanning have. `rotate`: a quarter turn or more (90, 180, 270) that
    every page is stored with."""
    objs = ["<< /Type /Catalog /Pages 2 0 R >>", None,
            "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>"]
    kids = []
    for text in pages:
        shows = []
        for k, line in enumerate(text.split("\n")):
            esc = line.replace("\\", "\\\\").replace("(", "\\(").replace(")", "\\)")
            shows.append(("T* " if k else "") + f"({esc}) Tj")
        stream = f"BT /F1 12 Tf 14 TL 72 720 Td {' '.join(shows)} ET"
        objs.append(f"<< /Length {len(stream.encode('latin-1'))} >>\nstream\n{stream}\nendstream")
        content = len(objs)
        box = f"/CropBox [{' '.join(format(v, 'g') for v in crop)}] " if crop else ""
        box += f"/Rotate {rotate} " if rotate else ""
        objs.append(f"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] {box}"
                    f"/Resources << /Font << /F1 3 0 R >> >> /Contents {content} 0 R >>")
        kids.append(f"{len(objs)} 0 R")
    objs[1] = f"<< /Type /Pages /Kids [{' '.join(kids)}] /Count {len(kids)} >>"
    out = bytearray(b"%PDF-1.4\n")
    offsets = []
    for n, body in enumerate(objs, 1):
        offsets.append(len(out))
        out += f"{n} 0 obj\n{body}\nendobj\n".encode("latin-1")
    xref = len(out)
    out += f"xref\n0 {len(objs) + 1}\n0000000000 65535 f \n".encode()
    out += "".join(f"{o:010d} 00000 n \n" for o in offsets).encode()
    out += f"trailer\n<< /Size {len(objs) + 1} /Root 1 0 R >>\nstartxref\n{xref}\n%%EOF\n".encode()
    return bytes(out)
