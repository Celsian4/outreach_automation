from __future__ import annotations

import pytest

from crecsearch import sources
from crecsearch.sources import Registry


class _S:
    def __init__(self, name):
        self.name = name
        self.years = (1873, None)


def test_register_and_get_by_name():
    r = Registry()
    s = _S("A")
    r.register(s)
    assert r.get("A") is s
    assert r.available() == ["A"]
    assert r.sources["A"] is s


def test_duplicate_name_rejected():
    r = Registry()
    r.register(_S("A"))
    with pytest.raises(ValueError):
        r.register(_S("A"))


def test_unknown_source_lists_available():
    r = Registry()
    r.register(_S("B"))
    r.register(_S("A"))
    with pytest.raises(KeyError) as e:
        r.get("nope")
    assert "A" in str(e.value) and "B" in str(e.value)
    assert r.available() == ["A", "B"]


def test_module_level_default_registry():
    assert sources.REGISTRY is sources.DEFAULT_REGISTRY.sources
    assert callable(sources.register) and callable(sources.get) and callable(sources.available)
