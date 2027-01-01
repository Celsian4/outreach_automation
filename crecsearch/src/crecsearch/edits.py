"""Where a place in a text is once the text was edited."""
from __future__ import annotations

import re
from bisect import bisect_left, bisect_right
from difflib import SequenceMatcher

__all__ = ["Edit", "moved"]

_CLOSE = 90_000         # words and spaces of one stretch times those of the other: past that, comparing the two
                        # closely takes seconds when they have little but their spaces in common
_TOKEN = re.compile(r"\s+|[^\W_]+|.", re.S)


class Edit:
    """A text and what it was changed to. The two are lined up word by word at most once,
    however many places are asked for."""

    def __init__(self, old: str, new: str):
        self.old, self.new = old, new
        self._lined: tuple[list[int], list[int], list[tuple[str, int, int, int, int]], list[str]] | None = None

    def _line_up(self) -> tuple[list[int], list[int], list[tuple[str, int, int, int, int]], list[str]]:
        """Where each word of the old and of the new text starts, the steps from one to the
        other, and the old text's words."""
        if self._lined is None:
            a, b = _TOKEN.findall(self.old), _TOKEN.findall(self.new)
            words = a
            starts_a, starts_b = [0], [0]
            for tokens, starts in ((a, starts_a), (b, starts_b)):
                for token in tokens:
                    starts.append(starts[-1] + len(token))
            head = tail = 0                                     # what is the same at both ends needs no comparing
            while head < min(len(a), len(b)) and a[head] == b[head]:
                head += 1
            while tail < min(len(a), len(b)) - head and a[-1 - tail] == b[-1 - tail]:
                tail += 1
            end_a, end_b = len(a) - tail, len(b) - tail
            steps = [("equal", 0, head, 0, head), ("equal", end_a, len(a), end_b, len(b))]
            steps += [(tag, i1 + head, i2 + head, j1 + head, j2 + head)
                      for tag, i1, i2, j1, j2 in _steps(a[head:end_a], b[head:end_b])]
            self._lined = starts_a, starts_b, steps, words
        return self._lined

    def moved(self, at: int, *, shared_after: bool | None, across: str | None = None) -> int | None:
        """Where character `at` of the old text is in the new one.

        `at` is the edge of a part of the text that a neighbouring passage repeats, which lies
        after it (`shared_after`) or before it. Words added exactly there belong to the shared
        side, unless they are a paragraph of their own; with `shared_after` None they all come
        before the place. When an edit runs across the place: None, or with `across` the edit's
        start ("before") or its end ("after")."""
        old, new = self.old, self.new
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
        starts_a, starts_b, steps, words = self._line_up()          # changes on both sides: line up the words
        pos = bisect_left(starts_a, at)
        if pos == len(starts_a) or starts_a[pos] != at:             # inside a word: the word's own edge
            if across is None:
                return None
            pos = bisect_right(starts_a, at) - 1 if across == "before" else pos
        spots: list[int] = []
        for tag, i1, i2, j1, j2 in steps:
            if tag == "equal" and i1 <= pos <= i2:
                spots.append(j1 + pos - i1)
            elif tag != "equal" and i1 < pos < i2:
                if across is None:
                    return None
                slid = _slid(steps, words, i1, i2, j1, pos) if tag == "delete" else None
                spots.append(slid if slid is not None else j1 if across == "before" else j2)
            elif tag != "equal" and pos in (i1, i2):
                spots += [j1] * (pos == i1) + [j2] * (pos == i2)
        return starts_b[min(spots) if shared_after else max(spots)] if spots else None


def _steps(a: list[str], b: list[str]) -> list[tuple[str, int, int, int, int]]:
    """The steps from the words `a` to the words `b`. Two long stretches are first lined up by
    their rarer words only, which is quick, and then each part that differs is compared closely
    if it is short enough for that."""
    if len(a) * len(b) <= _CLOSE:
        return SequenceMatcher(None, a, b, autojunk=False).get_opcodes()
    out: list[tuple[str, int, int, int, int]] = []
    for tag, i1, i2, j1, j2 in SequenceMatcher(None, a, b).get_opcodes():
        if tag == "replace" and (i2 - i1) * (j2 - j1) <= _CLOSE:
            out += [(kind, x1 + i1, x2 + i1, y1 + j1, y2 + j1) for kind, x1, x2, y1, y2 in
                    SequenceMatcher(None, a[i1:i2], b[j1:j2], autojunk=False).get_opcodes()]
        else:
            out.append((tag, i1, i2, j1, j2))
    return out


def _slid(steps: list[tuple[str, int, int, int, int]], words: list[str], i1: int, i2: int, j: int, pos: int) -> int | None:
    """Words `i1` to `i2` of the old text were taken out, leaving the new one at its word `j`,
    and `pos` lies among them. Where what was taken out begins as what follows it does, or ends
    as what precedes it does, the same change is as well one that begins or ends at `pos`
    (`a. b.` to `a.` loses `. b` or `b.`): the new text's word that `pos` is at then, else None."""
    ahead, back = pos - i1, i2 - pos
    if words[i1:pos] == words[i2:i2 + ahead] and any(
            tag == "equal" and (a1, b1) == (i2, j) and a2 - a1 >= ahead for tag, a1, a2, b1, _b2 in steps):
        return j + ahead
    if i1 >= back and words[pos:i2] == words[i1 - back:i1] and any(
            tag == "equal" and (a2, b2) == (i1, j) and a2 - a1 >= back for tag, a1, a2, _b1, b2 in steps):
        return j - back
    return None


def moved(old: str, new: str, at: int, *, shared_after: bool | None, across: str | None = None) -> int | None:
    """Where character `at` of `old` is in `new` (`Edit.moved`)."""
    return Edit(old, new).moved(at, shared_after=shared_after, across=across)
