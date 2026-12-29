"""Which sources are ranked together in a search, and how a source describes itself.

A search's results come as one list per group: the Record's sources in one, each other group (the
Statutes) in its own, so one source's scores never crowd out another's (Ruling S5). A source
names its group with a `group` attribute (default: the Record's) and describes itself to the
people searching with `label`, `about`, `text_from` and `cite`.
"""
from __future__ import annotations

from dataclasses import dataclass, replace
from typing import Iterable

RECORD_GROUP = "Congressional Record"
RECORD_CHAMBERS = ("senate", "house", "extensions", "digest")


@dataclass(frozen=True)
class Group:
    title: str
    sources: frozenset[str]
    chambers: frozenset[str] | None  # None: no restriction
    own: frozenset[str]              # every chamber, or kind of statute, its sources have
    hidden: frozenset[str]           # left out unless asked for (private laws)

    def narrowed(self, wanted: Iterable[str]) -> "Group | None":
        """This group limited to the chambers in `wanted` that it has; None when it has none."""
        chambers = frozenset(wanted) & self.own
        return replace(self, chambers=chambers) if chambers else None


def search_groups(registry, indexed: Iterable[str], *, sources: Iterable[str] | None = None,
                  private: bool = False, no_index_pages: bool = False) -> list[Group]:
    """The result lists of a search over `sources` (default: every indexed source), the Record's
    first. Hidden chambers (private laws) stay out unless `private`; `no_index_pages` leaves out
    the indexes and unnumbered pages of imported Globe PDFs."""
    wanted = set(sources) if sources else set(indexed)
    known = set(registry.available())
    by_title: dict[str, list[str]] = {}
    for name in sorted(wanted):
        src = registry.get(name) if name in known else None
        by_title.setdefault(getattr(src, "group", RECORD_GROUP), []).append(name)
    out = []
    for title in sorted(by_title, key=lambda t: (t != RECORD_GROUP, t)):
        names = by_title[title]
        srcs = [registry.get(n) for n in names if n in known]
        own = set().union(*(getattr(s, "chambers", RECORD_CHAMBERS) for s in srcs)) if srcs \
            else set(RECORD_CHAMBERS)
        hidden = set().union(*(getattr(s, "hidden_chambers", ()) for s in srcs)) if srcs else set()
        left_out = set() if private else hidden
        chambers = frozenset(own - left_out) if left_out else None
        if no_index_pages and any(getattr(s, "imported", False) for s in srcs):
            # the Globe PDFs' indexes and unnumbered pages; laws and the like are "unknown"
            chambers = frozenset({*RECORD_CHAMBERS, *own, "unknown"} - left_out)
        out.append(Group(title=title, sources=frozenset(names), chambers=chambers,
                         own=frozenset(own), hidden=frozenset(hidden)))
    return out


@dataclass(frozen=True)
class SourceInfo:
    name: str
    label: str      # what people call it
    about: str      # what it is, in a sentence
    text_from: str  # where its text comes from
    cite: str       # one citation in its own format
    group: str
    chamber_labels: dict[str, str]  # its kinds (of statute), for sources that have their own
    has_index_pages: bool           # it holds index and unnumbered pages a search can hide


def source_info(registry, name: str) -> SourceInfo:
    """How the source `name` describes itself; a source the registry doesn't know is its name."""
    src = registry.get(name) if name in registry.available() else None
    return SourceInfo(
        name=name, label=getattr(src, "label", name), about=getattr(src, "about", ""),
        text_from=getattr(src, "text_from", ""), cite=getattr(src, "cite", ""),
        group=getattr(src, "group", RECORD_GROUP),
        chamber_labels=dict(getattr(src, "chamber_labels", {})),
        has_index_pages=bool(getattr(src, "imported", False)))
