"""Read and write the golden-case file replayed by the VBA self-test.

Format (UTF-16LE with a byte-order mark, so VBA can assign the bytes to a String):

    =<case name>\\n
    <item>...            the case's record: keys fn, args, expect or error
    .\\n

An item is ``<key>:<type><length>\\n<value>\\n``. ``type`` is ``s`` (text), ``l``
(list: its value is items keyed 0, 1, ...) or ``r`` (record: items keyed by name).
``length`` counts UTF-16 code units, as VBA's ``Len`` does.
"""

from __future__ import annotations

from pathlib import Path
from typing import Any


def units(text: str) -> int:
    """Length in UTF-16 code units."""
    return len(text.encode("utf-16-le")) // 2


def _check_key(key: str) -> str:
    if ":" in key or "\n" in key or not key:
        raise ValueError(f"bad key {key!r}")
    return key


def encode_value(value: Any) -> tuple[str, str]:
    """``(type, text)`` for one value."""
    if isinstance(value, bool):
        return "s", "1" if value else "0"
    if isinstance(value, (str, int)):
        return "s", str(value)
    if isinstance(value, (list, tuple)):
        return "l", "".join(encode_item(str(i), v) for i, v in enumerate(value))
    if isinstance(value, dict):
        return "r", "".join(encode_item(k, v) for k, v in value.items())
    raise TypeError(f"can't encode {type(value).__name__}")


def encode_item(key: str, value: Any) -> str:
    kind, text = encode_value(value)
    return f"{_check_key(key)}:{kind}{units(text)}\n{text}\n"


def encode(value: dict) -> str:
    """A record's items (the top level is always a record)."""
    return encode_value(value)[1]


def _take(text: str, start: int, count: int) -> tuple[str, int]:
    """``count`` UTF-16 units of ``text`` from code-point index ``start``."""
    end, got = start, 0
    while got < count:
        got += 2 if ord(text[end]) > 0xFFFF else 1
        end += 1
    if got != count:
        raise ValueError("length splits a character")
    return text[start:end], end


def decode(text: str) -> dict:
    out: dict[str, Any] = {}
    pos = 0
    while pos < len(text):
        colon = text.index(":", pos)
        newline = text.index("\n", colon)
        key, kind, length = text[pos:colon], text[colon + 1], int(text[colon + 2:newline])
        raw, pos = _take(text, newline + 1, length)
        if text[pos] != "\n":
            raise ValueError(f"item {key!r} isn't followed by a newline")
        pos += 1
        if kind == "s":
            out[key] = raw
        elif kind == "r":
            out[key] = decode(raw)
        elif kind == "l":
            out[key] = list(decode(raw).values())
        else:
            raise ValueError(f"unknown type {kind!r}")
    return out


def write_file(cases: list[dict], path: Path) -> None:
    parts = []
    for case in cases:
        record = {k: v for k, v in case.items() if k != "name"}
        parts.append(f"={case['name']}\n{encode(record)}.\n")
    Path(path).write_bytes(b"\xff\xfe" + "".join(parts).encode("utf-16-le"))


def read_file(path: Path) -> list[dict]:
    text = Path(path).read_bytes()[2:].decode("utf-16-le")
    cases = []
    pos = 0
    while pos < len(text):
        newline = text.index("\n", pos)
        name = text[pos + 1:newline]
        end = newline + 1
        # Walk items until the "." line.
        while text[end] != ".":
            colon = text.index(":", end)
            nl = text.index("\n", colon)
            _, after = _take(text, nl + 1, int(text[colon + 2:nl]))
            end = after + 1
        record = decode(text[newline + 1:end])
        cases.append({"name": name, **record})
        pos = end + 2
    return cases
