"""Where a place in a text is once the text was edited."""
from __future__ import annotations

import re
from bisect import bisect_left, bisect_right
from difflib import SequenceMatcher

__all__ = ["moved"]

_LONG = 2000            # words and spaces: longer texts are compared less closely, or it takes seconds
_TOKEN = re.compile(r"\s+|[^\W_]+|.", re.S)


def moved(old: str, new: str, at: int, *, shared_after: bool | None, across: str | None = None) -> int | None:
    """Where character `at` of `old` is in `new`.

    `at` is the edge of a part of the text that a neighbouring passage repeats, which lies after
    it (`shared_after`) or before it. Words added exactly there belong to the shared side, unless
    they are a paragraph of their own; with `shared_after` None they all come before the place.
    When an edit runs across the place: None, or with `across` the edit's start ("before") or its
    end ("after")."""
    kept_before = new.startswith(old[:at])
    kept_after = len(new) >= len(old) - at and new.endswith(old[at:])
    if kept_before and kept_after and len(new) >= len(old):     # nothing changed but words added right here
        end = len(new) - (len(old) - at)
        if shared_after is None:
            return end
        return at if shared_after != ("\n\n" in new[at:end]) else end
    if kept_before:
        return at
    if kept_after:
        return len(new) - (len(old) - at)
    a, b = _TOKEN.findall(old), _TOKEN.findall(new)             # changes on both sides: line up the words
    starts_a, starts_b = [0], [0]
    for tokens, starts in ((a, starts_a), (b, starts_b)):
        for token in tokens:
            starts.append(starts[-1] + len(token))
    if at in starts_a:
        pos = starts_a.index(at)
    elif across is None:
        return None
    else:                                                       # inside a word: the word's own edge
        pos = bisect_right(starts_a, at) - 1 if across == "before" else bisect_left(starts_a, at)
    head = tail = 0                                             # what is the same at both ends needs no comparing
    while head < min(len(a), len(b)) and a[head] == b[head]:
        head += 1
    while tail < min(len(a), len(b)) - head and a[-1 - tail] == b[-1 - tail]:
        tail += 1
    end_a, end_b = len(a) - tail, len(b) - tail
    steps = [("equal", 0, head, 0, head), ("equal", end_a, len(a), end_b, len(b))]
    steps += [(tag, i1 + head, i2 + head, j1 + head, j2 + head) for tag, i1, i2, j1, j2 in
              SequenceMatcher(None, a[head:end_a], b[head:end_b], autojunk=len(a) > _LONG).get_opcodes()]
    spots: list[int] = []
    for tag, i1, i2, j1, j2 in steps:
        if tag == "equal" and i1 <= pos <= i2:
            spots.append(j1 + pos - i1)
        elif tag != "equal" and i1 < pos < i2:
            if across is None:
                return None
            spots.append(j1 if across == "before" else j2)
        elif tag != "equal" and pos in (i1, i2):
            spots += [j1] * (pos == i1) + [j2] * (pos == i2)
    return starts_b[min(spots) if shared_after else max(spots)] if spots else None
