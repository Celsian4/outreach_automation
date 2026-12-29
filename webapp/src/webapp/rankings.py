"""The ranked lists of the most recent searches, kept in memory.

A ranked list is ids and scores only (``crecsearch.search.Ranking``), so "Show the next 25", a
change of tab or a reload opens more of it without searching again. The least recently used
lists are forgotten beyond the site's limit; asking for more of a forgotten one runs the search
again.
"""
from __future__ import annotations

import threading
from collections import OrderedDict
from typing import Callable, Hashable


class KeptRankings:
    """Safe across threads. ``limit()`` is read at each ``put`` (it is a site setting)."""

    def __init__(self, limit: Callable[[], int]):
        self._limit = limit
        self._lists: OrderedDict[Hashable, dict] = OrderedDict()
        self._lock = threading.Lock()

    def get(self, key: Hashable) -> dict | None:
        """The lists of one search, {tab slug: Ranking}; marks it used."""
        with self._lock:
            lists = self._lists.get(key)
            if lists is not None:
                self._lists.move_to_end(key)
            return lists

    def put(self, key: Hashable, lists: dict) -> None:
        limit = max(int(self._limit()), 1)
        with self._lock:
            self._lists[key] = lists
            self._lists.move_to_end(key)
            while len(self._lists) > limit:
                self._lists.popitem(last=False)

    def __len__(self) -> int:
        with self._lock:
            return len(self._lists)
