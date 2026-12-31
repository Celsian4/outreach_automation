"""Passages that follow each other in a debate, read as one text with one citation.

The index cuts a debate into passages of about 300 words (`crecsearch.passages.make_passages`)
and stores each on its own, so all it knows of two neighbours is their two texts. They meet in
one of three ways:

- "shared": the second opens with the paragraph the first ends with (the index setting
  `overlap_paragraphs`), or with the piece of one that the cutting made;
- "same": the second goes on in the first one's last paragraph, which was longer than a passage
  and cut where a sentence ends;
- "break": the second starts a new paragraph.

The first shows in the texts. The other two look the same there, and the index does not keep
which it was. `meet` works it out by cutting each reading again with the index's own rules and
seeing which one gives the two passages back as they are stored. When both readings do, nothing
in the index can tell them apart, and it says "same", which is right for about four of five such
places in the scanned Record (`Meeting.sure` is False for those).

`join` puts passages in a row together, what they share shown once; `runs` says which of a
result's passages are in a row. Nothing here reads or writes the index.
"""
from __future__ import annotations

from dataclasses import dataclass, replace
from itertools import islice
from typing import Callable, Iterable, Mapping, Sequence

from crecsearch.citations import span
from crecsearch.config import DEFAULTS
from crecsearch.edits import moved
from crecsearch.model import Passage
from crecsearch.passages import _chunks, _cut, _join, _Piece

__all__ = ["SHARED_WORDS", "Cutting", "Joined", "Meeting", "join", "meet", "runs", "shared"]

SHARED_WORDS = 3        # fewer words in common at the edge of two passages can be chance
_PROBE = 200            # characters of the second passage that a cutting must begin it with
_FAR = 10 ** 6          # words still to come in a debate whose end is not in sight


def shared(first: str, second: str) -> int:
    """Characters at the end of `first` that also open `second`: the longest such that is whole
    paragraphs, sentences or words in both (white space before it in `first` and after it in
    `second`), however short; 0 for none."""
    if not first or not second:
        return 0
    at = first.find(second[0], max(len(first) - len(second), 0))
    while at >= 0:
        size = len(first) - at
        if second.startswith(first[at:]) and (not at or first[at - 1].isspace()) \
                and (size == len(second) or second[size].isspace()):
            return size
        at = first.find(second[0], at + 1)
    return 0


@dataclass(frozen=True)
class Cutting:
    """The index settings its passages were cut with."""
    words: int = int(DEFAULTS["passage_words"])
    min_words: int = int(DEFAULTS["passage_min_words"])
    max_words: int = int(DEFAULTS["passage_max_words"])
    overlap: int = int(DEFAULTS["overlap_paragraphs"])

    @classmethod
    def of(cls, setting: Callable[[str], str]) -> "Cutting":
        """From what reads a setting by name: `Index.setting`, `Config.get`."""
        return cls(*(int(setting(name)) for name in ("passage_words", "passage_min_words", "passage_max_words",
                                                     "overlap_paragraphs")))


@dataclass(frozen=True)
class Meeting:
    """How a passage meets the one after it. `chars`: the characters they share ("shared" only).
    `sure`: no other reading gives the two passages back when it is cut again."""
    kind: str
    chars: int = 0
    sure: bool = True


def _pieces(text: str, cutting: Cutting) -> list[_Piece]:
    out: list[_Piece] = []
    for paragraph in text.split("\n\n"):
        if paragraph.strip():
            out.extend(_chunks(_Piece(paragraph, "1", (), False), cutting.words, cutting.max_words))
    return out


def _again(text: str, lead: int, cutting: Cutting, more: int) -> list[str]:
    """The first two passages the index would cut from `text`, a stretch of a debate that starts
    where a passage starts: its first `lead` characters repeat the passage before, and `more`
    words follow it."""
    pieces, led, done = _pieces(text, cutting), 0, 0
    while led < len(pieces) and done < lead:    # the pieces the repeat is made of: the last may be the
        piece = pieces[led]                     # opening sentences of a longer one
        if lead - done < len(piece.text):
            pieces[led:led + 1] = piece.cut(lead - done + _blank(piece.text, lead - done))
        done += len(pieces[led].text) + _blank(text, done + len(pieces[led].text))
        led += 1
    made = _cut(pieces, cutting.words, cutting.min_words, cutting.max_words, cutting.overlap,
                lead=led, more_words=more)
    return [_join(chosen) for chosen in islice(made, 2)]


def _blank(text: str, at: int) -> int:
    """How many characters of white space `text` has from `at` on."""
    end = at
    while end < len(text) and text[end].isspace():
        end += 1
    return end - at


def meet(first: str, second: str, *, before: str = "", last: bool = False,
         cutting: Cutting | None = None) -> Meeting:
    """How the passage `first` meets `second`, the next one of its debate. `before`: the passage
    before `first` ("" for none), which says where `first` itself began; `last`: `second` is the
    debate's last passage."""
    cutting = cutting or Cutting()
    size = shared(first, second)
    if size and len(second[:size].split()) >= SHARED_WORDS:
        return Meeting("shared", size)
    lead = shared(before, first) if before else 0

    def gives(text: str) -> bool:
        made = _again(text, lead, cutting, 0 if last else _FAR)
        return len(made) == 2 and made[0] == first and (
            made[1] == second or (not last and made[1].startswith(second[:_PROBE])))

    same, apart = gives(f"{first} {second}"), gives(f"{first}\n\n{second}")
    if size and gives(first + second[size:]):       # a word or two in common, and cut so
        return Meeting("shared", size, not (same or apart))
    if same:
        return Meeting("same", sure=not apart)
    return Meeting("break", sure=apart)


@dataclass(frozen=True)
class Joined:
    """Passages in a row as one text. Passage `i` is `text[offsets[i]:ends[i]]`, after its own
    first `skips[i]` characters: those are 0 but where a correction left its opening unlike the
    end of the passage before, whose wording is the one shown."""
    passages: tuple[Passage, ...]
    text: str
    offsets: tuple[int, ...]
    skips: tuple[int, ...]
    meetings: tuple[Meeting, ...]     # how each passage meets the next: one fewer than the passages
    citation: str

    @property
    def ids(self) -> tuple[str, ...]:
        return tuple(p.passage_id for p in self.passages)

    @property
    def page_start(self) -> str:
        return self.passages[0].page_start

    @property
    def page_end(self) -> str:
        return self.passages[-1].page_end

    @property
    def ends(self) -> tuple[int, ...]:
        return tuple(at + len(p.text) - skip for p, at, skip in zip(self.passages, self.offsets, self.skips))

    def as_passage(self) -> Passage:
        """The whole as one passage: the first one's id and link, the joined text and citation."""
        return replace(self.passages[0], text=self.text, page_end=self.page_end, citation=self.citation)

    def own(self, i: int) -> int:
        """The character of passage `i` from which its text is its own: what comes before is
        the paragraph it repeats from the passage before (0 when it repeats none)."""
        return self.skips[i] + max(self.ends[i - 1] - self.offsets[i], 0) if i else 0

    def place(self, i: int, at: int) -> int:
        """Where character `at` of passage `i` is in the joined text."""
        return self.offsets[i] + max(at, self.skips[i]) - self.skips[i]

    def marks(self, spans: Sequence[Iterable[tuple[int, int]]]) -> list[tuple[int, int]]:
        """Spans of each passage's own text (one list for each passage) as spans of the joined
        text, in order, those of a shared paragraph once."""
        placed = sorted((self.place(i, start), self.place(i, min(end, len(p.text))))
                        for i, (p, own) in enumerate(zip(self.passages, spans)) for start, end in own)
        out: list[tuple[int, int]] = []
        for start, end in placed:
            if start >= end:
                continue
            if out and start <= out[-1][1]:
                out[-1] = (out[-1][0], max(out[-1][1], end))
            else:
                out.append((start, end))
        return out


def join(passages: Sequence[Passage], *, before: str = "", last: bool = False, cutting: Cutting | None = None,
         originals: Mapping[str, str | None] | None = None) -> Joined:
    """The passages, which follow each other in one debate, as one text: what two of them share
    is there once, a paragraph that ran from one into the next is whole again, and a blank line
    stands where a new paragraph began. The citation covers the first one's pages to the last's.

    `before`: the text of the passage before the first ("" for none); `last`: the last one given
    is the debate's last. `originals`: {passage id: text} as first read from the scan, for the
    passages corrected since; how they meet is worked out from those, since a correction can
    change what the cutting rules would make of a text.
    ValueError when the passages are not in a row, or no one citation covers them."""
    passages = tuple(passages)
    if not passages:
        raise ValueError("no passages to join")
    for a, b in zip(passages, passages[1:]):
        if b.debate_id != a.debate_id or b.ordinal != a.ordinal + 1:
            raise ValueError(f"{b.passage_id} does not follow {a.passage_id}")
    citation = span(passages[0], passages[-1]) if len(passages) > 1 else passages[0].citation
    if citation is None:
        raise ValueError(f"no one citation covers {passages[0].passage_id} to {passages[-1].passage_id}")
    read = [(originals or {}).get(p.passage_id) or p.text for p in passages]
    text, offsets, skips, meetings = passages[0].text, [0], [0], []
    for i in range(1, len(passages)):
        a, b = passages[i - 1].text, passages[i].text
        size, skip, gap = shared(a, b), 0, ""
        if size and len(b[:size].split()) >= SHARED_WORDS:
            how = Meeting("shared", size)
        else:
            how = meet(read[i - 1], read[i], before=read[i - 2] if i > 1 else before,
                       last=last and i == len(passages) - 1, cutting=cutting)
            if how.kind != "shared":
                size, gap = 0, " " if how.kind == "same" else "\n\n"
            elif (a, b) == (read[i - 1], read[i]):
                size = how.chars
            elif size:                              # corrected, and still a word or two in common
                how = replace(how, chars=size)
            else:                                   # corrected in one of the two only: the first one's wording stays
                skip = moved(read[i], b, how.chars, shared_after=False, across="after") or 0
                how, gap = Meeting("shared", 0, False), "" if b[skip:skip + 1].isspace() else " "
        offsets.append(len(text) + len(gap) - size)
        skips.append(skip)
        meetings.append(how)
        text += gap + b[size + skip:]
    return Joined(passages, text, tuple(offsets), tuple(skips), tuple(meetings), citation)


def runs(passages: Iterable[Passage]) -> list[list[Passage]]:
    """The passages (of one result, best first) as those that go together: each run in reading
    order, the runs in the order of their best passage. Passages go together when they follow
    each other in one debate and one citation can cover them."""
    order: dict[str, int] = {}
    for n, p in enumerate(passages):
        order.setdefault(p.passage_id, n)
    out: list[list[Passage]] = []
    seen: set[str] = set()
    for p in sorted(passages, key=lambda p: (p.debate_id, p.ordinal)):
        if p.passage_id in seen:
            continue
        seen.add(p.passage_id)
        run = out[-1] if out else None
        if run and p.debate_id == run[-1].debate_id and p.ordinal == run[-1].ordinal + 1 \
                and span(run[0], p) is not None:
            run.append(p)
        else:
            out.append([p])
    return sorted(out, key=lambda run: min(order[p.passage_id] for p in run))
