"""Small builders for synthetic units, debates and passages (no real govinfo data needed)."""
from __future__ import annotations

from dataclasses import replace
from datetime import date

import numpy as np

from crecsearch.model import Debate, Passage, Unit


def unit(unit_id: str = "U1", *, source: str = "CREC", day: date = date(2020, 3, 4),
         edition: str = "daily", chamber: str = "senate", scanned: bool = False, **kw) -> Unit:
    fields = dict(
        source=source, unit_id=unit_id, package_id=f"PKG-{day.isoformat()}", date=day,
        congress=116, session=2, chamber=chamber, edition=edition, volume=166,
        title=f"Title of {unit_id}", pdf_url=f"https://example.test/{unit_id}.pdf",
        details_url=f"https://example.test/{unit_id}", scanned=scanned, pages=("S1", "S2"))
    fields.update(kw)
    return Unit(**fields)


def debate(u: Unit, ordinal: int = 0, heading: str = "A HEADING") -> Debate:
    return Debate(source=u.source, debate_id=f"{u.unit_id}-d{ordinal}", unit_id=u.unit_id,
                  heading=heading, date=u.date, chamber=u.chamber, ordinal=ordinal)


def passage(d: Debate, ordinal: int, text: str, *, page: str = "S1", scanned: bool = False) -> Passage:
    return Passage(source=d.source, passage_id=f"{d.debate_id}-p{ordinal}", debate_id=d.debate_id,
                   ordinal=ordinal, text=text, page_start=page, page_end=page,
                   citation=f"166 Cong. Rec. {page} (daily ed. Mar. 4, 2020)",
                   pdf_url="https://example.test/x.pdf", scanned=scanned)


def unit_with(u: Unit, *debate_texts: list[str]) -> tuple[Unit, list[tuple[Debate, list[Passage]]]]:
    """A unit plus one debate per list of passage texts."""
    out = []
    for i, texts in enumerate(debate_texts):
        d = debate(u, i, heading=f"HEADING {i} OF {u.unit_id}")
        out.append((d, [passage(d, j, t, scanned=u.scanned) for j, t in enumerate(texts)]))
    return u, out


def vectors_for(debates_passages, dims: int = 8, seed: int = 0) -> np.ndarray:
    """Deterministic int8 vectors, one row per passage in order."""
    n = sum(len(ps) for _, ps in debates_passages)
    rng = np.random.default_rng(seed)
    return rng.integers(-127, 128, size=(n, dims), dtype=np.int8)


__all__ = ["unit", "debate", "passage", "unit_with", "vectors_for", "replace"]
