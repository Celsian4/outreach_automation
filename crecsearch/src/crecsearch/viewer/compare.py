"""Compare: one Globe page as each source read it, side by side (the AI OCR trial).

The test home holds the imported sources (globe-paddle, globe-dots, globe-pdftext: Congress.gov's
session PDFs read by each model, or their own text layer). They all come from the same PDFs, so
a page is named by its PDF and its place in it (Anchor), whatever page number each model read
there. `inspect --compare HOME` adds the main home's Internet Archive Globe, whose scans are
different, so its column is matched by printed page: the session, Appendix or not, and page
number (PageKey) the models read on that page, its item found by the citations of its indexed
passages.
"""
from __future__ import annotations

import re
import threading
from dataclasses import dataclass
from datetime import date

from crecsearch.sources.globe import GlobeSource, cite, session_span

IA_SOURCE = "globe"
_ANCHOR = re.compile(r"([A-Za-z0-9][A-Za-z0-9._-]*):(\d{1,5})")
_KEY = re.compile(r"(\d{1,2})-(\d)-(g|app)-(\d{1,4})")


@dataclass(frozen=True, order=True)
class PageKey:
    session: tuple[int, int]
    appendix: bool
    page: int

    def __str__(self) -> str:
        return f"{self.session[0]}-{self.session[1]}-{'app' if self.appendix else 'g'}-{self.page}"

    @classmethod
    def parse(cls, text: str) -> "PageKey":
        m = _KEY.fullmatch(text or "")
        if not m:
            raise ValueError(f"not a page key: {text!r} (like 33-1-g-1234)")
        return cls((int(m.group(1)), int(m.group(2))), m.group(3) == "app", int(m.group(4)))

    def citation(self) -> str:
        span = session_span(*self.session)
        day = span[0] if span else date(1833, 1, 1)
        return cite(day, str(self.page), str(self.page), appendix=self.appendix, session=self.session)

    def cite_prefix(self) -> str:
        """`Cong. Globe, 32d Cong., 1st Sess. ` (what the passages' citations start with)."""
        c = self.citation()
        return c[: c.rindex(f" {self.page} (") + 1]


@dataclass(frozen=True, order=True)
class Anchor:
    """A page of an imported PDF: the unit (the PDF's name) and the leaf (PDF page - 1)."""
    unit_id: str
    leaf: int

    def __str__(self) -> str:
        return f"{self.unit_id}:{self.leaf}"

    @classmethod
    def parse(cls, text: str) -> "Anchor":
        m = _ANCHOR.fullmatch(text or "")
        if not m:
            raise ValueError(f"not a page: {text!r} (like congress-33-session-1-part-1:12)")
        return cls(m.group(1), int(m.group(2)))


ORDER = {"globe-paddle": 0, "globe-dots": 1, "globe-pdftext": 2}


class Comparer:
    def __init__(self, viewer, ia=None):
        """`viewer`: the test home's Viewer; `ia`: the main home's (None: no Internet Archive)."""
        self.viewer, self.ia = viewer, ia
        self._leaves: dict[tuple[str, str], dict[PageKey, int]] = {}
        self._lock = threading.Lock()

    # -- which pages each unit has -----------------------------------------------------------
    def _imported(self) -> list[tuple[str, str]]:
        """(source, unit_id) of every imported Globe unit in the test home."""
        cat, reg = self.viewer.catalog, self.viewer.registry
        out = []
        for s in cat.sources():
            src = reg.sources.get(s["source"])
            if not (isinstance(src, GlobeSource) and src.imported):
                continue
            for y in cat.years(s["source"]):
                for p in cat.packages(s["source"], y["year"]):
                    out += [(s["source"], u["unit_id"]) for u in cat.units(s["source"], p["package_id"])]
        order = {"globe-paddle": 0, "globe-dots": 1, "globe-pdftext": 2}
        return sorted(out, key=lambda x: (order.get(x[0], 9), x[0], x[1]))

    def _leaf_map(self, viewer, source: str, unit_id: str) -> dict[PageKey, int]:
        key = (source, unit_id)
        with self._lock:
            if key in self._leaves:
                return self._leaves[key]
        where = viewer.catalog.locate(source, unit_id)
        raw = viewer.catalog.raw(source, where["package_id"], unit_id) if where else None
        found: dict[PageKey, int] = {}
        if raw is not None:
            try:
                pages = viewer.registry.get(source)._pages(raw)
            except ValueError:
                pages = []
            for p in pages:
                found.setdefault(PageKey(tuple(p["session"]), bool(p["appendix"]), int(p["page"])),
                                 p["leaf"])
        with self._lock:
            self._leaves[key] = found
        return found

    def _leaf_count(self, source: str, unit_id: str) -> int:
        key = ("#count", source, unit_id)
        with self._lock:
            if key in self._leaves:
                return self._leaves[key]
        where = self.viewer.catalog.locate(source, unit_id)
        raw = self.viewer.catalog.raw(source, where["package_id"], unit_id) if where else None
        n = len(raw.summary.get("pages") or []) if raw is not None else 0
        with self._lock:
            self._leaves[key] = n
        return n

    def _units(self) -> list[str]:
        return sorted({u for _, u in self._imported()})

    def anchors(self) -> list[Anchor]:
        """Every page of every imported PDF, in order."""
        out = []
        for unit_id in self._units():
            n = max(self._leaf_count(s, u) for s, u in self._imported() if u == unit_id)
            out += [Anchor(unit_id, leaf) for leaf in range(n)]
        return out

    def key_of(self, source: str, unit_id: str, leaf: int) -> PageKey | None:
        """The printed page `source` read on that leaf (None: no page number or session)."""
        return next((k for k, v in self._leaf_map(self.viewer, source, unit_id).items() if v == leaf),
                    None)

    def _ia_unit(self, key: PageKey) -> str | None:
        rec = self.ia.catalog.record if self.ia else None
        if rec is None:
            return None
        row = rec.execute(
            "SELECT u.unit_id FROM passages p JOIN units u ON u.id = p.unit "
            "WHERE p.source=? AND p.citation LIKE ? AND CAST(p.page_start AS INTEGER) <= ? "
            "AND CAST(p.page_end AS INTEGER) >= ? ORDER BY u.unit_id LIMIT 1",
            (IA_SOURCE, key.cite_prefix().replace("%", "") + "%", key.page, key.page)).fetchone()
        return row[0] if row else None

    # -- one page ------------------------------------------------------------------------------
    def _column(self, viewer, source: str, unit_id: str, leaf: int) -> dict:
        t = viewer.unit(source, unit_id)
        p = t.pages[leaf]
        return {"source": source, "unit_id": unit_id, "leaf": leaf,
                "lines": [{"text": ln.text, "status": ln.status, "note": ln.note, "bad": ln.bad,
                           "hyphen": ln.hyphen}
                          for ln in p.lines],
                "garbled": p.flags.get("garbled_share", 0.0), "label": p.label}

    def compare(self, at: Anchor) -> dict:
        imported = [(s, u) for s, u in self._imported() if u == at.unit_id]
        if not imported:
            raise KeyError(f"no imported PDF {at.unit_id}")
        columns, readings = [], []
        for source, unit_id in sorted(imported, key=lambda x: (ORDER.get(x[0], 9), x[0])):
            if not 0 <= at.leaf < self._leaf_count(source, unit_id):
                columns.append({"source": source, "missing": True,
                                "why": "this model has no output for this PDF page"})
                continue
            key = self.key_of(source, unit_id, at.leaf)
            if key is not None:
                readings.append(key)
            columns.append({**self._column(self.viewer, source, unit_id, at.leaf),
                            "reads": f"{key.cite_prefix()}{key.page}" if key else None})
        # the printed page the models agree on (most votes; ties: the first column's)
        key = max(readings, key=lambda k: (readings.count(k), -readings.index(k))) if readings else None
        if self.ia is not None:
            unit_id = self._ia_unit(key) if key else None
            leaf = self._leaf_map(self.ia, IA_SOURCE, unit_id).get(key) if unit_id else None
            if leaf is not None:
                columns.append({**self._column(self.ia, IA_SOURCE, unit_id, leaf),
                                "reads": f"{key.cite_prefix()}{key.page}"})
            else:
                columns.append({"source": IA_SOURCE, "missing": True,
                                "why": ("no model read a page number and session here, so it "
                                        "can't be found on Internet Archive") if key is None else
                                       f"no indexed Internet Archive page for {key.cite_prefix()}{key.page}"})
        anchors = self.anchors()
        i = anchors.index(at) if at in anchors else None
        first = imported[0]
        return {"key": str(at),
                "label": f"{at.unit_id}, PDF page {at.leaf + 1}"
                         + (f" · {key.cite_prefix()}{key.page}" if key else " · no page number read"),
                "scan": f"/page.png?source={first[0]}&unit={at.unit_id}&page={at.leaf}",
                "columns": columns,
                "prev": str(anchors[i - 1]) if i else None,
                "next": str(anchors[i + 1]) if i is not None and i + 1 < len(anchors) else None}
