"""Record model: units (one granule), debates and passages."""
from __future__ import annotations

from dataclasses import dataclass
from datetime import date
from typing import Literal


@dataclass(frozen=True)
class Unit:
    source: str
    unit_id: str
    package_id: str
    date: date
    congress: int
    session: int
    chamber: str
    edition: Literal["bound", "daily"]
    volume: int
    title: str
    pdf_url: str
    details_url: str
    scanned: bool
    pages: tuple[str, str] | None


@dataclass(frozen=True)
class Debate:
    source: str
    debate_id: str
    unit_id: str
    heading: str
    date: date
    chamber: str
    ordinal: int


@dataclass(frozen=True)
class Passage:
    source: str
    passage_id: str
    debate_id: str
    ordinal: int
    text: str
    page_start: str
    page_end: str
    citation: str
    pdf_url: str
    scanned: bool
