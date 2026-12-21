"""Compare: one printed Globe page as each source read it, side by side (the AI OCR trial).

The test home holds the imported sources (globe-paddle, globe-dots, globe-pdftext: Congress.gov's
session PDFs read by each model, or their own text layer); `inspect --compare HOME` adds the
main home's Internet Archive Globe. A page is named by its session, Appendix or not, and printed
page number (PageKey), as each source's own reading of the pages gives them, so a page a source
numbered wrongly shows as missing there. The Internet Archive item holding a page is found by the
citations of its indexed passages.
"""
from __future__ import annotations

import re
import threading
from dataclasses import dataclass
from datetime import date

from crecsearch.sources.globe import GlobeSource, cite, session_span

IA_SOURCE = "globe"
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

    def keys(self) -> list[PageKey]:
        out = set()
        for source, unit_id in self._imported():
            out.update(self._leaf_map(self.viewer, source, unit_id))
        return sorted(out)

    def key_of(self, source: str, unit_id: str, leaf: int) -> PageKey | None:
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

    def compare(self, key: PageKey) -> dict:
        columns, scan, seen = [], None, set()
        for source, unit_id in self._imported():
            leaf = self._leaf_map(self.viewer, source, unit_id).get(key)
            if leaf is None:
                continue
            if source in seen:  # a page in two of one source's files: the first
                continue
            seen.add(source)
            columns.append(self._column(self.viewer, source, unit_id, leaf))
            if scan is None:
                scan = f"/page.png?source={source}&unit={unit_id}&page={leaf}"
        for source in sorted({s for s, _ in self._imported()} - seen,
                             key=lambda s: {"globe-paddle": 0, "globe-dots": 1, "globe-pdftext": 2}.get(s, 9)):
            at = {"globe-paddle": 0, "globe-dots": 1, "globe-pdftext": 2}.get(source, 9)
            pos = sum(1 for c in columns if {"globe-paddle": 0, "globe-dots": 1,
                                             "globe-pdftext": 2}.get(c["source"], 9) < at)
            columns.insert(pos, {"source": source, "missing": True})
        if self.ia is not None:
            unit_id = self._ia_unit(key)
            leaf = self._leaf_map(self.ia, IA_SOURCE, unit_id).get(key) if unit_id else None
            columns.append(self._column(self.ia, IA_SOURCE, unit_id, leaf) if leaf is not None
                           else {"source": IA_SOURCE, "missing": True})
        keys = self.keys()
        i = keys.index(key) if key in keys else None
        return {"key": str(key), "label": f"{key.cite_prefix()}{key.page}",
                "scan": scan, "columns": columns,
                "prev": str(keys[i - 1]) if i else None,
                "next": str(keys[i + 1]) if i is not None and i + 1 < len(keys) else None}
