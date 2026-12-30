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
    # the bound volume's year when it differs from the date's (a debate of Jan 1-3 printed in
    # the previous year's volume); None: the date's year. See `year`.
    volume_year: int | None = None

    @property
    def year(self) -> int:
        """The year the unit is cited and filed under: a bound unit's volume year, else the
        year of its date."""
        return self.volume_year if self.volume_year is not None else self.date.year


def filed_by_debate(source: str) -> bool:
    """Whether a source's passages are filed under their own debate's year instead of their unit's.
    A unit of the Globe (`globe`, `globe-...`) is a whole session or reel, months over more than one
    year; the Record is cited, and so filed, by its volume's year."""
    return source == "globe" or source.startswith("globe-")


def filed_year(source: str, unit_year: int, day: date) -> int:
    """The year a passage is filed and filtered under: `unit_year` is its unit's `year`, `day` its debate's date."""
    return day.year if filed_by_debate(source) else unit_year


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
    # words embedded before the text but not shown or keyword-indexed: what the passage is part
    # of (a statute's name and section), for passages that don't say it themselves; "" for none
    context: str = ""

    @property
    def embed_text(self) -> str:
        return f"{self.context}\n\n{self.text}" if self.context else self.text
