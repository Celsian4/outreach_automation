"""Source interface and registry; each source lists, fetches, parses and splits its units."""
from __future__ import annotations

from dataclasses import dataclass
from datetime import date
from typing import TYPE_CHECKING, Iterator, Protocol

from crecsearch.model import Debate, Passage, Unit

if TYPE_CHECKING:
    from crecsearch.config import Config
    from crecsearch.govinfo import GovInfo


# Which source covers which years. Bound volumes from DIGITAL_BOUND_FROM on have text
# (CRECB-digital, to the present); SCANNED_FROM to DIGITAL_BOUND_FROM - 1 are scans
# (CRECB-scanned, Ruling H). The daily edition (CREC) is on govinfo from DAILY_FROM. Where both
# editions exist the bound one is preferred: the indexer skips (and later drops) a year's daily
# edition once the bound edition covers that year, unless keep_daily_where_bound is 1.
SCANNED_FROM = 1873
DIGITAL_BOUND_FROM = 2000
DAILY_FROM = 1994


@dataclass(frozen=True)
class UnitRef:
    source: str
    package_id: str
    granule_id: str


@dataclass(frozen=True)
class RawUnit:
    ref: UnitRef
    summary: dict
    html: bytes


class Source(Protocol):
    """A record source. Optionally it has `probe(client, ref)`, a cheap request for a unit's
    content (the indexer's outage probe, about units fetched or failing; without it the unit is
    fetched again). Optionally it
    also has `issue_parts(client, year) -> dict[date, set[str]]`,
    each day of calendar `year` it has published and the package ids printing it (for the bound
    edition, the ids its `list_units` gives, so the indexer can tell which days its listings
    hold); daily and bound sources that have it take part in preferring the bound edition (see
    crecsearch.indexer). Optionally it describes itself to people searching with `label`,
    `about`, `text_from` and `cite` (and `group`, `chambers`, `hidden_chambers`,
    `chamber_labels`), read by crecsearch.groups."""
    name: str
    years: tuple[int, int | None]
    edition: str  # "bound" or "daily"

    def list_units(self, client: "GovInfo", start: date, end: date) -> Iterator[UnitRef]: ...

    def fetch(self, client: "GovInfo", ref: UnitRef) -> RawUnit: ...

    def parse(self, raw: RawUnit) -> Unit: ...

    def split(self, unit: Unit, raw: RawUnit, cfg: "Config") -> list[tuple[Debate, list[Passage]]]: ...


class Registry:
    """A set of sources by name; tests build their own, the app uses DEFAULT_REGISTRY."""

    def __init__(self) -> None:
        self.sources: dict[str, Source] = {}

    def register(self, source: Source) -> None:
        if source.name in self.sources:
            raise ValueError(f"source already registered: {source.name}")
        self.sources[source.name] = source

    def get(self, name: str) -> Source:
        try:
            return self.sources[name]
        except KeyError:
            raise KeyError(f"unknown source {name!r}; available: {', '.join(self.available())}") from None

    def available(self) -> list[str]:
        return sorted(self.sources)


DEFAULT_REGISTRY = Registry()
REGISTRY = DEFAULT_REGISTRY.sources
register = DEFAULT_REGISTRY.register
get = DEFAULT_REGISTRY.get
available = DEFAULT_REGISTRY.available

# the built-in sources register themselves in DEFAULT_REGISTRY (imported last: they use the above)
from crecsearch.sources import govinfo_articles as _govinfo_articles  # noqa: E402,F401
from crecsearch.sources import crecb_scanned as _crecb_scanned  # noqa: E402,F401
from crecsearch.sources import statutes as _statutes  # noqa: E402,F401
from crecsearch.sources import globe as _globe  # noqa: E402,F401
