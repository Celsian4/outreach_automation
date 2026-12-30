"""The Congressional Globe (1833-1873) from Internet Archive's public-domain microfilm scans.

Not on govinfo. Internet Archive's collection `pub_united-states-congress-congressional-globe`
holds about 2,500 items: one issue each (about 17 pages) to 1865, whole microfilm reels (300 to
1,300 pages, some named `..._index_N` though they hold debates) after that, and the Appendix.
Each item has Tesseract OCR with word boxes (`_chocr.html.gz`) and printed page numbers read by
Internet Archive (`_page_numbers.json`). Requests go through the govinfo client's `content`
(rate limits, retries, pause); its api key is only ever sent to api.govinfo.gov, so this source
needs no key (`needs_key`).

A unit is one item. Fetching downloads its word boxes, rebuilds each page's reading order
(`crecsearch.columns`: the plain OCR text mixes the columns) and keeps only the rebuilt text,
pages joined by "\\f", with each page's running head and Internet Archive's page number in the
summary.

The printed page of each scanned page (leaf) is agreed by votes: Internet Archive's number and
the numbers in the page's running head each vote for an offset (page - leaf), and a leaf takes
the offset that at least `PAGE_VOTES` leaves within `PAGE_WINDOW` of it agree on (a misread
number, or the year in the head, never gathers enough). Leaves with no agreed page (title
pages, the index's roman pages) are left out and logged, never cited with a guessed page. (An
imported PDF's are kept, apart from the debates: chamber "index" or "unnumbered"; see `_pages`.)

Item names are no guide to dates (an "index" reel may hold an Appendix; a "1872" reel, the
session that began in Dec. 1871), so the Congress and session are read from the pages: runs of
pages numbered without going back vote (title pages `SECOND SESSION FORTY-FIRST CONGRESS`,
session lines `35TH Cona....lst Sess.` under the running head, read through common OCR
slips, each page's month and day, printed years); a page naming another session keeps its
own (pages bound in from another session). Each page's date is its head's day within its
session (`Feb. 25,` on one page, `1852.` on the facing one), else its month (`Dec. 1843.`),
else carried. A page with no session is left out and logged once. A page is the Appendix
when its head says so; a head without the title goes by the item's majority. An appendix
page's own chamber line (`Ho. of Reps.`, `Senate.`) wins over the carried one, and running-
head lines are dropped from the text before splitting.

Splitting is the scanned Record's (`ocr.clean`, `ocr.split_debates`, `make_passages`); every
passage is flagged scanned, cited `Cong. Globe, 39th Cong., 1st Sess. 2544 (1866)` (appendix
pages `Cong. Globe App., ...`) and linked to its leaf on archive.org. A unit is filed under
its item's year, the year its listing gave it.
"""
from __future__ import annotations

import gzip
import json
import logging
import re
import threading
from datetime import date
from typing import TYPE_CHECKING, Iterator
from urllib.parse import quote, urlencode

from crecsearch import columns, ocr
from crecsearch.model import Debate, Passage, Unit
from crecsearch.passages import make_passages
from crecsearch.sessions import SESSIONS, congress_began, session_label, session_of
from crecsearch.sources import RawUnit, UnitRef, register

if TYPE_CHECKING:
    from crecsearch.config import Config
    from crecsearch.govinfo import GovInfo

log = logging.getLogger(__name__)

NAME = "globe"
COLLECTION = "pub_united-states-congress-congressional-globe"
FIRST_YEAR, LAST_YEAR = 1833, 1873
ARCHIVE = "https://archive.org"
PAGE_WINDOW = 6
PAGE_VOTES = 3
_ID = re.compile(r"[A-Za-z0-9][A-Za-z0-9._-]*")
_MONTHS = {"jan": 1, "feb": 2, "mar": 3, "apr": 4, "may": 5, "jun": 6, "jul": 7, "aug": 8,
           "sep": 9, "oct": 10, "nov": 11, "dec": 12}
_DAY = re.compile(r"\b(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\.?,?\s+(\d{1,2})\b")
_WEEKDAYS = ("mon", "tue", "wed", "thu", "fri", "sat", "sun")
_WEEKDAY = re.compile(r"\b(Mon|Tues|Wednes|Thurs|Fri|Satur|Sun)day\b", re.IGNORECASE)
_YEAR = re.compile(r"\b(1[78]\d\d)\b")
_NUMBER = re.compile(r"^\[?(\d{1,4})[.,;:\]]*$")
_SENATE = re.compile(r"^\s*(?:SENATE\s*[.,]?\s*$|IN\s+(?:THE\s+)?SENATE\b)", re.IGNORECASE)
_HOUSE = re.compile(r"^\s*(?:HOUSE\s+OF\s+REPRESENTATIVES\s*[.,]?\s*$"
                    r"|IN\s+THE\s+HOUSE\s+OF\s+REPRESENTATIVES\b)", re.IGNORECASE)
# `35TH Cona.... lst Sess.`, `347TH Conc....`, `Q8rH Cone.....Ist Sess.`, `93p ConGREss, 2D Sassen.`
_SESSION = re.compile(r"(?<![A-Za-z0-9])([0-9Q][0-9]{0,3})[A-Za-z]{0,3}\.?\s*C[o0][nm][gcaeo]\w*"
                      r"\W{0,15}?(?:([0-9lIi|]{1,2})\s*[A-Za-z]{0,2}\.?|(SPEC)\.?)\s*S[EeAa][Ss]",
                      re.IGNORECASE)
_ORDINALS = {"FIRST": 1, "SECOND": 2, "THIRD": 3, "FOURTH": 4, "FIFTH": 5, "SIXTH": 6,
             "SEVENTH": 7, "EIGHTH": 8, "NINTH": 9, "TENTH": 10, "ELEVENTH": 11, "TWELFTH": 12,
             "THIRTEENTH": 13, "FOURTEENTH": 14, "FIFTEENTH": 15, "SIXTEENTH": 16,
             "SEVENTEENTH": 17, "EIGHTEENTH": 18, "NINETEENTH": 19, "TWENTIETH": 20,
             "THIRTIETH": 30, "FORTIETH": 40}
_TENS = {"TWENTY": 20, "THIRTY": 30, "FORTY": 40}
# title pages: `SECOND SESSION FORTY-FIRST CONGRESS`
_TITLE_SESSION = re.compile(r"\b(FIRST|SECOND|THIRD|SPECIAL)\s+SESSION,?\s+(?:OF\s+THE\s+)?"
                            r"([A-Z]+(?:[-\s][A-Z]+)?)\s+CONGRESS", re.IGNORECASE)
_HEAD_YEAR = re.compile(r"^\W*(1[78]\d\d)\W*$")
_MONTH_YEAR = re.compile(r"\b(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\.?,?\s+(1[78]\d\d)\b")
_DATED = re.compile(r"\b(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\.?\s+\d{1,2},\s+(1[78]\d\d)\b")
TOP_LINES = 4
# the running title in capitals, whole or as OCR leaves it (`APPEND` / `1X TO THE`, `DIX TO THE`,
# `APPRNDIX`, `APPEND!`); never "the Appendix" in running text
_APPENDIX = re.compile(r"APP[EFR]ND|PPEND|\bAPPEN\b|NDIX\s+T|\bDIX\s+TO\b|\b[1I]X\s+TO\s+THE|\bX\s+TO\s+THE\s+CONG")
_LAW = re.compile(r"\bBe\s+it\s+(?:further\s+)?enacted\b|\bresolved\s+by\s+the\s+Senate\s+and\s+House", re.IGNORECASE)
_SENATOR_CUE = re.compile(r"\bSenator\s+from\b", re.IGNORECASE)
_GLOBE = re.compile(r"\bGLOBE\b", re.IGNORECASE)
_FULL_DATE = re.compile(r"\d{4}-\d\d-\d\d")
_HEAD_SENATE = re.compile(r"(?:^|[.\]\)—-]\s*)S[Ee][Nn][Aa][Tt][Ee]\.?\s*$", re.IGNORECASE)
_HOUSE_CUE = re.compile(r"\bMr\.\s*(?:Speaker|Chairman)\b", re.IGNORECASE)
_SENATE_CUE = re.compile(r"\bMr\.\s*President\b", re.IGNORECASE)
_HEAD_HOUSE = re.compile(r"\bH[o0]?\.?\s*[o0][fr]\.?\s*Reps?\b|\bHouse\s+of\s+Rep", re.IGNORECASE)
_BOTH = re.compile(r"\bSenate\s+and\s+(?:H\.|House)", re.IGNORECASE)


# ---- page numbers, dates, chambers -----------------------------------------------------------
def head_numbers(head: list[str]) -> list[int]:
    """Numbers of 1 to 4 digits standing alone in running-head lines."""
    out = []
    for line in head:
        for tok in line.split():
            m = _NUMBER.match(tok)
            if m:
                out.append(int(m.group(1)))
    return out


_ROMAN = re.compile(r"(?=[MDCLXVI])M{0,3}(?:CM|CD|D?C{0,3})(?:XC|XL|L?X{0,3})(?:IX|IV|V?I{0,3})")
_ROMAN_VALUES = ((1000, "M"), (900, "CM"), (500, "D"), (400, "CD"), (100, "C"), (90, "XC"), (50, "L"),
                 (40, "XL"), (10, "X"), (9, "IX"), (5, "V"), (4, "IV"), (1, "I"))


def to_roman(n: int) -> str:
    out = ""
    for value, sign in _ROMAN_VALUES:
        while n >= value:
            out, n = out + sign, n - value
    return out


def roman_numbers(head: list[str]) -> list[int]:
    """Roman page numbers in running-head lines: alone on a line, or (two letters or more) at
    either end of one."""
    out = []
    for line in head:
        toks = [t.strip("[].,;: ") for t in line.split()]
        for k in {0, len(toks) - 1} if toks else ():
            tok = toks[k].upper()
            if _ROMAN.fullmatch(tok) and (len(toks) == 1 or (len(tok) > 1 and toks[k] in (tok, tok.lower()))):
                n = 0
                for value, sign in _ROMAN_VALUES:
                    while tok.startswith(sign):
                        n, tok = n + value, tok[len(sign):]
                out.append(n)
    return out


def page_numbers(ia: list[str | None], heads: list[list[str]], *, window: int = PAGE_WINDOW,
                 need: int = PAGE_VOTES, lost_heads: bool = False) -> list[int | None]:
    """The printed page of each leaf, by offset votes (see the module docstring); None where
    fewer than `need` leaves within `window` agree. `lost_heads` (imported session PDFs, whose
    first leaves are front matter, not an issue's masthead page): a leaf before the numbered
    ones whose head is the Globe's own but lost its number is numbered too."""
    n = len(ia)
    votes: list[set[int]] = []
    for i in range(n):
        own = set()
        if ia[i] and ia[i].isdigit():
            own.add(int(ia[i]) - i)
        own.update(x - i for x in head_numbers(heads[i] if i < len(heads) else []))
        votes.append(own)
    out: list[int | None] = []
    for i in range(n):
        counts: dict[int, int] = {}
        for j in range(max(0, i - window), min(n, i + window + 1)):
            for off in votes[j]:
                counts[off] = counts.get(off, 0) + 1
        # an offset agreed by enough leaves; the leaf's own reading first, then the best supported
        good = [(off, k) for off, k in counts.items() if k >= need and i + off > 0]
        if not good:
            out.append(None)
            continue
        off = max(good, key=lambda ok: (ok[0] in votes[i], ok[1]))[0]
        # a leaf with no reading of its own needs readings on both sides (a title page before
        # the first numbered page gets none), or to be one of the last two leaves after them,
        # or readings after it and a head of the Globe's own (a page whose number OCR lost)
        before = any(off in votes[j] for j in range(max(0, i - window), i))
        after = any(off in votes[j] for j in range(i + 1, min(n, i + window + 1)))
        last = max((j for j in range(n) if off in votes[j]), default=-1)
        globe_head = lost_heads and i < len(heads) and bool(_GLOBE.search(" ".join(heads[i])))
        if off in votes[i] or (before and (after or i - last <= 2)) or (after and globe_head):
            out.append(i + off)
        else:
            out.append(None)
    return out


def session_span(congress: int, session: int) -> tuple[date, date] | None:
    """First and last day of a session (0: the Senate's special session)."""
    if session == 0:
        first = next((b for c, s, b, _ in SESSIONS if c == congress and s == 1), None)
        if first is None:
            return None
        began = congress_began(congress)
        return (began, date.fromordinal(first.toordinal() - 1)) if began < first else None
    return next(((b, e) for c, s, b, e in SESSIONS if c == congress and s == session), None)


def _span_years(found: tuple[int, int]) -> set[int]:
    span = session_span(*found)
    return set(range(span[0].year, span[1].year + 1)) if span else set()


def _congresses(token: str) -> set[int]:
    """The Congresses an OCR'd number may be: `35`; `347` (a stray 7 before TH) 34;
    `93` (2 read as 9) 23; `Q8` 28; `8` (its first digit lost) 28 or 38."""
    d = token.upper().replace("Q", "2")
    if not d.isdigit():
        return set()
    if len(d) == 1:
        found = {10 * k + int(d) for k in (2, 3, 4)}
    else:
        found = {int(d[i:i + 2]) for i in range(len(d) - 1)}
        if d[0] == "9":
            found.add(int("2" + d[1]))
    return {c for c in found if 23 <= c <= 42}


def _title_session(text: str) -> tuple[int, int] | None:
    m = _TITLE_SESSION.search(text)
    if not m:
        return None
    words = re.split(r"[-\s]+", m.group(2).upper())
    if len(words) == 2 and words[0] in _TENS and words[1] in _ORDINALS:
        congress = _TENS[words[0]] + _ORDINALS[words[1]]
    elif len(words) == 1 and words[0] in _ORDINALS:
        congress = _ORDINALS[words[0]]
    else:
        return None
    session = {"FIRST": 1, "SECOND": 2, "THIRD": 3, "SPECIAL": 0}[m.group(1).upper()]
    found = (congress, session)
    return found if 23 <= congress <= 42 and session_span(*found) else None


def head_session(lines: list[str], years: set[int] | None = None) -> tuple[int, int] | None:
    """Congress and session printed on a page: a running head (`37th Cong....3d Sess.`, OCR'd as
    `347TH Cona....lst Sess.` and the like, `33d Cong.—Spec. Sess.`) or a title page (`SECOND
    SESSION FORTY-FIRST CONGRESS`). An OCR'd number may be several Congresses: only those with
    such a session in one of `years` (when given) count, and it must come down to one."""
    text = " ".join(lines)
    titled = _title_session(text)
    if titled and (not years or _span_years(titled) & years):
        return titled
    for m in _SESSION.finditer(text):
        if m.group(3):
            session = 0
        else:
            first = m.group(2)[0]
            session = 1 if first in "1lIi|" else int(first) if first in "23" else None
        if session is None:
            continue
        found = {(c, session) for c in _congresses(m.group(1)) if session_span(c, session)}
        if years:
            found = {f for f in found if _span_years(f) & years}
        if len(found) == 1:
            return found.pop()
    return None


def head_years(lines: list[str], head_lines: int) -> list[int]:
    """Years printed in a page's head: anywhere in its first `head_lines` lines (the running
    head), and below them only standing alone (`1858.]`) or after a month (`Dec. 1843`,
    `December 4, 1871`), never in running text (`the law of 1862`)."""
    out = []
    for k, line in enumerate(lines):
        if k < head_lines:
            out += [int(y) for y in _YEAR.findall(line)]
            continue
        if len(line.split()) <= 3:
            out += [int(m.group(1)) for t in line.split() for m in [_HEAD_YEAR.match(t)] if m]
        else:
            out += [int(m.group(2)) for m in _MONTH_YEAR.finditer(line)]
            out += [int(y) for y in _DATED.findall(line)]
    return [y for y in out if FIRST_YEAR - 1 <= y <= LAST_YEAR]


def _month_year(lines: list[str], session: tuple[int, int],
                span: tuple[date, date] | None = None) -> date | None:
    """A day in the session from a `Dec. 1843` head (appendix pages print month and year)."""
    span = span or session_span(*session)
    for m in _MONTH_YEAR.finditer(" ".join(lines)):
        month, year = _MONTHS[m.group(1).lower()[:3]], int(m.group(2))
        first = date(year, month, 1)
        last = date(year + (month == 12), month % 12 + 1, 1)
        if first <= span[1] and last > span[0]:
            return min(max(first, span[0]), span[1])
    return None


def head_appendix(head: list[str]) -> bool:
    """The running head names the Appendix (`APPENDIX TO THE CONGRESSIONAL GLOBE`, often split
    over lines or misread); only short lines count, so running text never does."""
    return bool(_APPENDIX.search(" ".join(x for x in head if len(x.split()) <= 10)))


def _flat(text: str) -> str:
    return " ".join(text.split())


def _days(text: str, span: tuple[date, date]) -> list[date]:
    """The days in the session that the first month and day in `text` can be (the year printed
    beside it, if one fits, else every year of the session it fits in)."""
    m = _DAY.search(text)
    if not m:
        return []
    month, day = _MONTHS[m.group(1).lower()[:3]], int(m.group(2))
    days = [d for y in range(span[0].year, span[1].year + 1)
            for d in [_safe_date(y, month, day)] if d and span[0] <= d <= span[1]]
    printed = {int(y) for y in _YEAR.findall(text)}
    return [d for d in days if d.year in printed] or days


def day_line(line: str, span: tuple[date, date]) -> date | None:
    """The day a line of its own opens (`TUESDAY, February 25, 1868.`, `IN SENATE. Monday, March
    2.`): only if it falls in the session and on that weekday, so a misread one is not taken."""
    flat = _flat(line)
    if len(flat) > 90 or len(flat.split()) > 10 or not (w := _WEEKDAY.search(flat)):
        return None
    want = _WEEKDAYS.index(w.group(1).lower()[:3])
    return next((d for d in _days(flat[w.start():].title(), span) if d.weekday() == want), None)


def page_dates(heads: list[list[str]], texts: list[str], span: tuple[date, date], *,
               appendix: bool = False) -> list[tuple[date | None, dict[str, date]]]:
    """(date or None, {day line: its day}) per page, for pages of one session in order.

    Debates are printed day after day, so of all the days the pages' heads (3 each), day lines
    (3) and short lines at the top of the text, where a head can end up (1), only those on the
    heaviest chain that never goes back count: one misread date, or a date mentioned in the
    text, loses to the pages around it and never runs on. A head within 3 days of the day in
    force also counts (the Senate's Tuesday may be printed after the House's), and so does one
    that two of the six nearest printed heads bear out (weeks printed out of order). The Appendix prints
    speeches in any order: there each page's own date counts."""
    events = []  # (page, place on it, weight, days, line)
    months: list[date | None] = []
    for i, (head, text) in enumerate(zip(heads, texts)):
        lines = text.split("\n")
        # (a day line on the wrong weekday was misread: not evidence)
        top = [x for x in lines[:TOP_LINES] if not _WEEKDAY.search(x)
               and (len(x.split()) <= 5 or (len(x.split()) <= 12 and _GLOBE.search(x)))]
        if days := _days(" ".join(head), span):
            events.append((i, 0, 3, days, None))
        elif days := _days(" ".join(top), span):
            events.append((i, 0, 1, days, None))
        months.append(_month_year(head + top, (0, 0), span))
        for k, x in enumerate(lines, 1):
            if d := day_line(x, span):
                events.append((i, k, 3, [d], _flat(x)))
    out: list[tuple[date | None, dict[str, date]]] = [(None, {}) for _ in heads]
    if appendix:
        for i, place, _, days, _line in events:
            if out[i][0] is None or place == 0:
                out[i] = (days[0], {})
        return [(d or m, x) for (d, x), m in zip(out, months)]
    # heaviest chain: best[day] = (weight, last event, its day, the chain before)
    best: dict[date, tuple] = {}
    for n, (_, _, weight, days, _) in enumerate(events):
        new = {}
        for d in days:
            before = max((v for day, v in best.items() if day <= d), key=lambda v: v[0], default=None)
            new[d] = ((before[0] if before else 0) + weight, n, d, before)
        for d, v in new.items():
            if d not in best or v[0] > best[d][0]:
                best[d] = v
    chain: dict[int, date] = {}
    link = max(best.values(), key=lambda v: v[0], default=None)
    while link:
        chain[link[1]] = link[2]
        link = link[3]
    # the days printed in heads, to tell a stretch printed out of order from a misread head
    printed = [(n, e[3]) for n, e in enumerate(events) if e[1] == 0 and e[2] == 3]
    place_of = {n: k for k, (n, _) in enumerate(printed)}

    def backed(n: int, day: date) -> bool:
        k = place_of.get(n)
        near = printed[max(0, k - 3):k] + printed[k + 1:k + 4] if k is not None else []
        return sum(any(abs((d - day).days) <= 1 for d in days) for _, days in near) >= 2

    # each page: its head's day, else the day in force when it begins
    now, at = None, 0
    for i in range(len(heads)):
        start, lines = None, {}
        while at < len(events) and events[at][0] == i:
            _, place, weight, days, line = events[at]
            day = chain.get(at)
            if day is None and now and weight == 3:
                day = next((d for d in days if abs((d - now).days) <= 3 or backed(at, d)), None)
            if day and place == 0:
                start = day
            elif day:
                lines[line] = day
                if start is None and now is None:
                    start = day
            now = day or now
            at += 1
        if start is None:
            before = max((d for d in [out[i - 1][0], *out[i - 1][1].values()] if d), default=None) if i else None
            month = months[i]
            if month and not (before and (before.year, before.month) == (month.year, month.month)):
                start = month if before is None or before <= month else before
            else:
                start = before
        out[i] = (start, lines)
    return out


def head_date(lines: list[str], prev: date | None, fallback_year: int | None, *,
              years: tuple[int, int] | None = None,
              session: tuple[int, int] | None = None,
              span: tuple[date, date] | None = None) -> date | None:
    """The date in a page's running head, if one reads as a day in a session near the last.
    The year is the first in the text within `years` (the item's; page numbers like 1835 and
    OCR noise are not years), else the last date's (rolling over in January), else
    `fallback_year`; with `session` (read from the head), the day must fall in it, in
    whichever of its years fits. `span`: the session's days, when the file name gives them (a
    special session `session_of` can't name)."""
    text = " ".join(lines)
    m = _DAY.search(text)
    if not m:
        return None
    month, day = _MONTHS[m.group(1).lower()[:3]], int(m.group(2))
    found = [int(y) for y in _YEAR.findall(text)]
    found = [y for y in found if years is None or years[0] <= y <= years[1]]
    candidates = found[:1]
    if prev is not None:
        candidates.append(prev.year + (1 if month < prev.month - 6 else 0))
    if fallback_year is not None:
        candidates.append(fallback_year)
    named = span is not None
    span = span or (session_span(*session) if session else None)
    if span:
        candidates.extend(range(span[0].year, span[1].year + 1))
    for year in dict.fromkeys(candidates):
        try:
            d = date(year, month, day)
        except ValueError:
            continue
        if not named and session_of(d) is None:
            continue
        if span and not span[0] <= d <= span[1]:
            continue
        if prev is not None and not (prev.toordinal() - 3 <= d.toordinal() <= prev.toordinal() + 300):
            continue
        return d
    return None


def chamber_mark(line: str) -> str | None:
    if _SENATE.match(line):
        return "senate"
    if _HOUSE.match(line):
        return "house"
    return None


def head_chamber(head: list[str]) -> str | None:
    """The chamber a running head names: `Ho. of Reps.` / `H. of Reps.` anywhere in a short
    line, `Senate.` ending one (`Kansas—Mr. Clay. Senate.`); never "the Senate" in running
    text, and nothing for `Senate and H. of Reps.`"""
    found = None
    for line in head:
        flat = line.strip()
        if len(flat.split()) > 12:
            continue
        if _BOTH.search(flat):
            return None
        if _HEAD_HOUSE.search(flat):
            return "house"
        if _HEAD_SENATE.search(flat) and len(flat.split()) <= 8:
            found = found or "senate"
    return found


# ---- source ----------------------------------------------------------------------------------
def _item_date(item: dict) -> date | None:
    value = str(item.get("date") or "")
    m = re.match(r"(\d{4})(?:-(\d\d)-(\d\d))?", value)
    if not m:
        y = item.get("year")
        return date(int(y), 1, 1) if str(y or "").isdigit() else None
    if m.group(2):
        try:
            return date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        except ValueError:
            pass
    return date(int(m.group(1)), 1, 1)


def _body(data: bytes) -> str:
    """chOCR text, whether the server sent the .gz file as is or decoded it."""
    if data[:2] == b"\x1f\x8b":
        data = gzip.decompress(data)
    return data.decode("utf-8", errors="replace")


class GlobeSource:
    needs_key = False
    chambers = ("senate", "house")

    def __init__(self, name: str = NAME, collection: str = COLLECTION, *, imported: bool = False):
        """`imported`: units come from scripts/import_ocr.py (pages OCR'd from Congress.gov's
        session PDFs), never fetched; their summary names the session, the Appendix and the
        PDF's address, from the file name."""
        self.name = name
        self.collection = collection
        self.imported = imported
        self.years = (FIRST_YEAR, LAST_YEAR)
        self.edition = "bound"
        # how the source describes itself to people searching (crecsearch.groups.source_info)
        self.label = "Congressional Globe (new scan reading)" if imported else "Congressional Globe"
        self.about = "Debates in Congress from 1833 to 1873, before the Congressional Record began."
        self.text_from = ("Text read by newer software from the Library of Congress's page scans."
                          if imported else
                          "Text read from Internet Archive scans of microfilm, so some words are misread.")
        self.cite = "Cong. Globe, 39th Cong., 1st Sess. 2544 (1866)"
        self._items: list[dict] | None = None
        self._lock = threading.Lock()

    # -- listing ---------------------------------------------------------------------------
    def items(self, client: "GovInfo") -> list[dict]:
        """The collection's items (identifier, date, year, title, imagecount), read once."""
        with self._lock:
            if self._items is None:
                q = urlencode({"q": f"collection:{self.collection}",
                               "fl[]": ["identifier", "date", "year", "title", "imagecount", "volume"],
                               "rows": 20000, "output": "json"}, doseq=True)
                data = json.loads(client.content(f"{ARCHIVE}/advancedsearch.php?{q}"))
                docs = data.get("response", {}).get("docs") or []
                self._items = [d for d in docs if _ID.fullmatch(str(d.get("identifier", "")))]
            return self._items

    def list_units(self, client: "GovInfo", start: date, end: date) -> Iterator[UnitRef]:
        if self.imported:
            return
        found = []
        for item in self.items(client):
            d = _item_date(item)
            if d is not None and start <= d <= end:
                found.append((d, item["identifier"]))
        for _, ident in sorted(found):
            yield UnitRef(self.name, ident, ident)

    def probe(self, client: "GovInfo", ref: UnitRef) -> None:
        client.content_head(f"{ARCHIVE}/metadata/{quote(ref.package_id)}/metadata")

    # -- fetching --------------------------------------------------------------------------
    def fetch(self, client: "GovInfo", ref: UnitRef) -> RawUnit:
        if self.imported:
            raise ValueError(f"{self.name}: imported only (scripts/import_ocr.py), not fetched")
        ident = ref.package_id
        if not _ID.fullmatch(ident):
            raise ValueError(f"not an archive.org identifier: {ident!r}")
        meta = json.loads(client.content(f"{ARCHIVE}/metadata/{quote(ident)}"))
        names = {f.get("name") for f in meta.get("files") or []}
        ocr_name = next((n for n in (f"{ident}_chocr.html.gz", f"{ident}_hocr.html") if n in names), None)
        if ocr_name is None:
            raise ValueError(f"{ident}: no word-box OCR file")
        pages = columns.parse_hocr(_body(client.content(f"{ARCHIVE}/download/{quote(ident)}/{quote(ocr_name)}")))
        ia: dict[int, str] = {}
        if f"{ident}_page_numbers.json" in names:
            pn = json.loads(client.content(f"{ARCHIVE}/download/{quote(ident)}/{quote(ident)}_page_numbers.json"))
            for p in pn.get("pages") or []:
                if isinstance(p.get("leafNum"), int):
                    ia[p["leafNum"]] = str(p.get("pageNumber") or "")
        texts, info = [], []
        for leaf, page in enumerate(pages):
            rebuilt = columns.rebuild(page)
            texts.append(rebuilt.text)
            info.append({"leaf": leaf, "ia": ia.get(leaf, ""), "head": list(rebuilt.head),
                         "columns": rebuilt.columns, "words": rebuilt.words,
                         "dropped": rebuilt.dropped})
        md = meta.get("metadata") or {}
        summary = {"identifier": ident, "title": str(md.get("title") or ident),
                   "date": str(md.get("date") or ""), "year": str(md.get("year") or ""),
                   "volume": str(md.get("volume") or ""), "pages": info}
        return RawUnit(ref, summary, "\f".join(texts).encode("utf-8"))

    # -- reading ---------------------------------------------------------------------------
    @staticmethod
    def appendix(summary: dict) -> bool:
        return "appendix" in summary["identifier"].lower() or "appendix" in summary["title"].lower()

    def _pages(self, raw: RawUnit, *, log_skipped: bool = False, front: bool = False) -> list[dict]:
        """Per leaf: printed page, date, session, appendix or not, chamber (carried, and the
        page's own), text; only leaves with a page and a session (the others are logged when
        `log_skipped`).

        `front` (imported PDFs): the other pages with text too, `kind` "index" (Roman-numbered:
        the indexes, appropriations lists and laws bound in front, `page` as `LXXIX`) or
        "unnumbered" (title pages and pages whose number OCR lost, `page` as `[PDF p. 3]`);
        numbered pages have `kind` None.

        An imported session PDF's summary names its session (from the file name), which
        decides for every page, and whether its name says Appendix: if it does, every page is;
        if not, the heads decide as for any item (Congress.gov's names don't always say).

        Item names are no guide to dates (an "index" reel may hold an Appendix, a "1872" reel
        the session of Dec. 1871), so the session is read from the pages. A run of pages is
        numbered on without going back (a new session starts again at 1); title pages before
        it belong to it. A run's session is the one its pages vote for: a session named on a
        title page (10) or in a page's head (5 each), the item's full date if it has one (2),
        each page's month and day in one of the run's years (1), each year printed (0.5).
        A page whose own head names another session that fits the run's years (pages bound in
        from another session) keeps its own. A page's date is its head's day within its
        session, where the days run on in order (page_dates), else its `Dec. 1843` month, else
        carried from the page before or after in the same session, else the item's date (or the session's first day) brought into the
        session."""
        info = raw.summary["pages"]
        texts = raw.html.decode("utf-8").split("\f")
        if len(texts) != len(info):
            raise ValueError(f"{raw.ref.granule_id}: {len(texts)} pages of text for {len(info)}")
        heads = [p["head"] for p in info]
        numbers = page_numbers([p["ia"] for p in info], heads, lost_heads=self.imported)
        romans: list[int | None] = [None] * len(info)
        if self.imported:
            own_roman = [roman_numbers(h) for h in heads]
            romans = page_numbers([""] * len(info), [[str(x) for x in r] for r in own_roman])
            # a Roman page before the debates is not one of them that lost its number
            numbers = [None if r is not None and own and not head_numbers(h) else n
                       for n, r, own, h in zip(numbers, romans, own_roman, heads)]
        tops = [h + t.split("\n")[:TOP_LINES] for h, t in zip(heads, texts)]
        item_day = _item_date(raw.summary)
        full_day = item_day if item_day and _FULL_DATE.match(str(raw.summary.get("date") or "")) else None
        item_year = item_day.year if item_day else None
        page_years = [[y for y in head_years(top, len(h))
                       if item_year is None or abs(y - item_year) <= 2]
                      for top, h in zip(tops, heads)]
        # the Appendix is told by its heads (items are misnamed: some "index" reels hold the
        # Appendix); a head without the title (the facing page's) goes by the item's majority
        # the Appendix by runs (it is numbered from 1 apart from the debates): a run is the
        # Appendix when a quarter of its numbered pages show the title, so pages whose title
        # OCR lost go with their run; the item's name only when no page shows a title at all
        signs = [head_appendix(t) for t in tops]
        appendix = [False] * len(info)
        any_sign = any(_GLOBE.search(" ".join(t)) or x for t, x, n in zip(tops, signs, numbers)
                       if n is not None)
        for run in _runs(numbers):
            numbered = [i for i in run if numbers[i] is not None]
            seen = sum(signs[i] for i in numbered)
            if raw.summary.get("appendix") is True:  # the file name says so
                is_app = True
            else:
                is_app = (seen >= max(1, len(numbered) / 4)) if any_sign else self.appendix(raw.summary)
            for i in run:
                appendix[i] = is_app

        sessions: list[tuple[int, int] | None] = [None] * len(info)
        own: list[tuple[int, int] | None] = [None] * len(info)
        named = raw.summary.get("session")  # the file name's, for imported session PDFs
        named = tuple(named) if isinstance(named, (list, tuple)) and len(named) == 2 else None
        days = raw.summary.get("session_days")  # a special session's, which its number can't give
        days = tuple(date.fromisoformat(d) for d in days) if days else None

        def span_of(found):
            return days if days and found == named else session_span(*found)

        if named and span_of(named):
            sessions = [named] * len(info)
        for run in ([] if named and span_of(named) else _runs(numbers)):
            years = {y for i in run for y in page_years[i]} or ({item_year} if item_year else set())
            for i in run:
                own[i] = head_session(tops[i], set(page_years[i]) or years)
            votes: dict[tuple[int, int], float] = {}

            def vote(found, weight):
                if found and session_span(*found):
                    votes[found] = votes.get(found, 0) + weight
            for i in run:
                t = _title_session(" ".join(tops[i]))
                vote(t, 10)
                if not t:
                    vote(own[i], 5)
                m = _DAY.search(" ".join(tops[i]))
                if m:
                    month, day = _MONTHS[m.group(1).lower()[:3]], int(m.group(2))
                    for found in {session_of(d) for y in years for d in [_safe_date(y, month, day)] if d}:
                        vote(found, 1)
                for y in page_years[i]:
                    for c, s_, b, e in SESSIONS:
                        if b.year <= y <= e.year and 23 <= c <= 42:
                            vote((c, s_), 0.5)
            if full_day and session_of(full_day):
                vote(session_of(full_day), 2)
            if not votes:
                continue
            chosen = max(votes, key=lambda f: (votes[f], f == (session_of(full_day) if full_day else None)))
            for i in run:
                sessions[i] = own[i] if own[i] and own[i] != chosen else chosen

        # dates within each page's session (see page_dates)
        dates: list[date | None] = [None] * len(info)
        day_lines: list[dict[str, date]] = [{} for _ in info]
        block: list[int] = []
        for i in range(len(info) + 1):
            same = (i < len(info) and block and sessions[i] == sessions[block[0]]
                    and appendix[i] == appendix[block[0]])
            if block and not same:
                if (ses := sessions[block[0]]) is not None:
                    found = page_dates([heads[k] for k in block], [texts[k] for k in block],
                                       span_of(ses), appendix=appendix[block[0]])
                    for k, (day, lines) in zip(block, found):
                        dates[k], day_lines[k] = day, lines
                block = []
            block.append(i)
        for order in (range(len(info)), range(len(info) - 1, -1, -1)):
            last = None
            for i in order:
                if sessions[i] is None:
                    continue
                if dates[i] is not None:
                    last = max([dates[i], *day_lines[i].values()]) if order[0] == 0 else dates[i]
                elif last is not None and span_of(sessions[i])[0] <= last <= span_of(sessions[i])[1]:
                    dates[i] = last
        for i, ses in enumerate(sessions):
            if ses is not None and dates[i] is None:
                span = span_of(ses)
                dates[i] = min(max(item_day, span[0]), span[1]) if item_day else span[0]

        out, skipped, chamber = [], [], None
        for p, number, text, top, ses, day, app in zip(info, numbers, texts, tops, sessions, dates,
                                                       appendix):
            mine = head_chamber(top) if app else head_chamber(p["head"])
            chamber = mine or chamber
            kind = None
            if number is None or ses is None or day is None:
                if not (front and self.imported and ses and day and text.strip()):
                    if text.strip():
                        skipped.append(p["leaf"])
                    continue
                roman = romans[p["leaf"]]
                kind = "index" if roman is not None else "unnumbered"
                number = to_roman(roman) if roman is not None else f"[PDF p. {p['leaf'] + 1}]"
                app = raw.summary.get("appendix") is True or head_appendix(top)
            out.append({"leaf": p["leaf"], "page": number, "date": day, "session": ses, "kind": kind,
                        "day_lines": day_lines[p["leaf"]], "chamber": chamber, "own_chamber": mine, "appendix": app, "text": text})
        if skipped and log_skipped:
            log.warning("%s: %d leaves left out (no agreed page number or session): %s",
                        raw.ref.granule_id, len(skipped), _ranges(skipped))
        return out

    def parse(self, raw: RawUnit) -> Unit:
        s = raw.summary
        pages = self._pages(raw, log_skipped=True, front=self.imported)
        pages = [p for p in pages if not p["kind"]] or pages  # (only front matter: go by it)
        if not pages:
            raise ValueError(f"{raw.ref.granule_id}: no page with a page number and a session")
        first = pages[0]
        congress, session = first["session"]
        listed = _item_date(s)
        ident = s["identifier"]
        vol = re.match(r"\d+", s.get("volume") or "")
        return Unit(source=self.name, unit_id=ident, package_id=ident, date=first["date"],
                    congress=congress, session=session, chamber=first["chamber"] or "unknown",
                    edition="bound", volume=int(vol.group()) if vol else 0,
                    title=s["title"], pdf_url=s.get("pdf_url") or f"{ARCHIVE}/details/{ident}",
                    details_url=s.get("pdf_url") or f"{ARCHIVE}/details/{ident}", scanned=True,
                    pages=(str(pages[0]["page"]), str(pages[-1]["page"])),
                    volume_year=listed.year if listed and listed.year != first["date"].year else None)

    def split(self, unit: Unit, raw: RawUnit, cfg: "Config") -> list[tuple[Debate, list[Passage]]]:
        if unit.unit_id != raw.ref.granule_id:
            raise ValueError(f"unit {unit.unit_id!r} does not match {raw.ref.granule_id!r}")
        every = self._pages(raw, front=self.imported)
        pages = [p for p in every if not p["kind"]]
        supplement = raw.summary.get("supplement") is True
        if not every:
            return []
        sections = {x.strip() for x in cfg.get("sections").split(",")}
        # pages are labelled by leaf while cleaning and splitting: a reel can hold two sessions,
        # each numbered from 1, so printed numbers repeat
        by_leaf = {str(p["leaf"]): p for p in every}
        paras = ocr.clean("\f".join(_drop_head_lines(p["text"], p["page"], p["appendix"]) for p in pages),
                          [str(p["leaf"]) for p in pages]) if pages else []
        # the chamber in force: the page's head, then IN SENATE / HOUSE OF REPRESENTATIVES lines
        # (split_debates keeps the text's order, so it is carried from debate to debate)
        chamber = None
        out = []
        day_at: dict[str, date] = {}  # leaf -> the last day line read on it (TUESDAY, February 25, 1868.)
        for heading, group in _by_own_chamber(ocr.split_debates(paras), by_leaf):
            if not group:
                continue
            first = by_leaf.get(group[0].page or "")
            if first is None:
                continue
            # (IN SENATE. / TUESDAY, February 25, 1868. / Prayer...: the line stands just below)
            day = None
            for text in (heading or "", *(x.text for x in group[:4])):
                day = first["day_lines"].get(_flat(text))
                if day or not (ocr.is_heading(text) or chamber_mark(_flat(text)) or not text):
                    break
            day = day or day_at.get(group[0].page) or first["date"]
            for text, leaf in [(heading or "", group[0].page), *((x.text, x.page) for x in group)]:
                if found := (by_leaf.get(leaf or "") or {}).get("day_lines", {}).get(_flat(text)):
                    day_at[leaf] = found
            marks = [m for para in group for m in [chamber_mark(" ".join(para.text.split()))] if m]
            if is_law(group):
                ch = None  # the laws printed in the Appendix are neither chamber's
            else:
                ch = (chamber_mark(" ".join(group[0].text.split()))
                      or address_chamber(group, strong=True) or first["own_chamber"]
                      or address_chamber(group) or chamber or first["chamber"])
                # carried on: the last chamber line in the debate, else the debate's own chamber
                chamber = (marks[-1] if marks else None) or ch or chamber
            ch = ch or "unknown"
            if ch in ("senate", "house") and ch not in sections:
                continue
            ordinal = len(out)
            debate = Debate(source=unit.source, debate_id=f"{unit.unit_id}-d{ordinal}",
                            unit_id=unit.unit_id,
                            heading=heading or f"{unit.title} (page {first['page']})",
                            date=day, chamber=ch, ordinal=ordinal)
            passages = self._passages(debate, group, by_leaf, raw, cfg, supplement)
            if passages:
                out.append((debate, passages))
        # the pages outside the debates, each run of one kind a "debate" of its own with that kind
        # as its chamber, so they can be left out of a search (or deleted) without a new import
        for run in _kind_runs(every):
            kind, first, last = run[0]["kind"], run[0], run[-1]
            group = ocr.clean("\f".join(_drop_head_lines(p["text"], p["page"], p["appendix"]) for p in run), [str(p["leaf"]) for p in run])
            ordinal = len(out)
            name = "Index and front matter" if kind == "index" else "Unnumbered pages"
            where = str(first["page"]) if first is last else f"{first['page']}-{last['page']}"
            debate = Debate(source=unit.source, debate_id=f"{unit.unit_id}-d{ordinal}",
                            unit_id=unit.unit_id, heading=f"{name}, {unit.title} ({where})",
                            date=first["date"], chamber=kind, ordinal=ordinal)
            passages = self._passages(debate, group, by_leaf, raw, cfg, supplement)
            if passages:
                out.append((debate, passages))
        return out

    @staticmethod
    def _passages(debate: Debate, group, by_leaf: dict[str, dict], raw: RawUnit, cfg: "Config",
                  supplement: bool) -> list[Passage]:
        passages = []
        info = raw.summary["pages"]
        for i, (text, l0, l1) in enumerate(make_passages(group, cfg)):
            start, end = by_leaf[l0], by_leaf[l1]
            p0, p1 = str(start["page"]), str(end["page"])
            if (end["session"] != start["session"] or start["kind"] == "unnumbered"
                    or end["leaf"] < start["leaf"]
                    or (not start["kind"] and int(p1) < int(p0))):
                p1 = p0  # a passage running into the next session cites its first page only
            passages.append(Passage(
                source=debate.source, passage_id=f"{debate.debate_id}-p{i}",
                debate_id=debate.debate_id, ordinal=i, text=text, page_start=p0, page_end=p1,
                citation=cite(start["date"], p0, p1, appendix=start["appendix"],
                              session=start["session"], supplement=supplement),
                pdf_url=(f"{info[start['leaf']]['link']}/mode/1up"  # a PDF made of other scans
                         if info[start["leaf"]].get("link") else
                         f"{raw.summary['pdf_url']}#page={start['leaf'] + 1}"
                         if raw.summary.get("pdf_url") else
                         f"{ARCHIVE}/details/{debate.unit_id}/page/n{start['leaf']}/mode/1up"),
                scanned=True))
        return passages


def address_chamber(paras, *, strong: bool = False) -> str | None:
    """The chamber a debate's forms of address show: `Mr. Speaker` / `Mr. Chairman` (the House,
    and its Committee of the Whole) against `Mr. President` (2 each) and `the Senator from` (the
    Senate). One side twice the other's; `strong`: at least 2 and three times the other's."""
    text = " ".join(p.text for p in paras)
    house = len(_HOUSE_CUE.findall(text))
    senate = 2 * len(_SENATE_CUE.findall(text)) + len(_SENATOR_CUE.findall(text))
    for side, mine, other in (("house", house, senate), ("senate", senate, house)):
        if strong and mine >= 2 and mine >= 3 * other:
            return side
        if not strong and mine and mine >= 2 * other:
            return side
    return None


def is_law(paras) -> bool:
    """An act or resolution as printed (`Be it enacted ...` twice or more, no one addressed)."""
    text = " ".join(p.text for p in paras)
    return (len(_LAW.findall(text)) >= 2 and not _HOUSE_CUE.search(text)
            and not _SENATE_CUE.search(text))


def _by_own_chamber(debates, by_leaf):
    """Debates cut again where a page's own chamber (an appendix head's `Ho. of Reps.` or
    `Senate`) changes: a speech whose heading OCR lost runs into the next one otherwise."""
    for heading, group in debates:
        current, chamber, first = [], None, True
        for para in group:
            mine = (by_leaf.get(para.page or "") or {}).get("own_chamber")
            if current and mine and chamber and mine != chamber:
                yield (heading if first else ""), current
                current, first = [], False
            chamber = mine or chamber
            current.append(para)
        if current:
            yield (heading if first else ""), current


def _kind_runs(pages: list[dict]) -> list[list[dict]]:
    """The pages with a `kind`, in runs of neighbouring pages of one kind."""
    runs: list[list[dict]] = []
    before = None
    for p in pages:
        if p["kind"]:
            if before is not None and before["kind"] == p["kind"]:
                runs[-1].append(p)
            else:
                runs.append([p])
        before = p
    return runs


def _safe_date(year: int, month: int, day: int) -> date | None:
    try:
        return date(year, month, day)
    except ValueError:
        return None


def _runs(numbers: list[int | None]) -> list[list[int]]:
    """Leaves in runs of pages numbered on without going back; leaves with no number join the
    run after them (title pages), or the last run."""
    runs, current, pending, last = [], [], [], None
    for i, n in enumerate(numbers):
        if n is None:
            pending.append(i)
            continue
        if last is not None and n < last:
            runs.append(current)
            current = []
        current += pending + [i]
        pending, last = [], n
    if current or pending:
        if current:
            current += pending
            runs.append(current)
        elif runs:
            runs[-1] += pending
        else:
            runs.append(pending)
    return runs


def head_line_marks(text: str, page: int | str, appendix: bool = False) -> set[int]:
    """Indexes of the lines `_drop_head_lines` drops from a page's text."""
    lines = text.split("\n")
    edge = set(range(min(3, len(lines)))) | set(range(max(0, len(lines) - 3), len(lines)))

    def head_line(k: int, x: str) -> bool:
        flat = x.strip()
        if k in edge and flat.strip(" .,[]") == str(page):
            return True
        if k >= TOP_LINES or not flat:
            return False
        toks = flat.split()
        if _GLOBE.search(flat) and len(toks) <= 7:
            return True
        if _SESSION.search(flat) and len(toks) <= 12:
            return True
        if len(toks) <= 3 and (_DAY.fullmatch(flat.strip(" .,[]{}()")) or _HEAD_YEAR.match(flat)
                               or _MONTH_YEAR.fullmatch(flat.strip(" .,[]{}()"))):
            return True
        if appendix and len(toks) <= 5 and (_HEAD_HOUSE.search(flat) or _BOTH.search(flat)
                                            or re.fullmatch(r"\W*Senate\W*", flat, re.IGNORECASE)):
            return True
        return False
    return {k for k, x in enumerate(lines) if head_line(k, x)}


def _drop_head_lines(text: str, page: int, appendix: bool = False) -> str:
    """The page's text without running-head lines the head strip missed: a line that is only
    its printed page number (first or last three lines), and in its first `TOP_LINES` lines
    the title (`APPENDIX TO THE CONGRESSIONAL GLOBE.`), the session line (`35TH Cona....lst
    Sess.`), a lone date or year, and on appendix pages the chamber (`Ho. of Reps.`,
    `Senate.`). Left in, they read as debate headings and run one heading over many pages."""
    drop = head_line_marks(text, page, appendix)
    return "\n".join(x for k, x in enumerate(text.split("\n")) if k not in drop)


def cite(day: date, first: str, last: str, *, appendix: bool = False,
         session: tuple[int, int] | None = None, supplement: bool = False) -> str:
    """`Cong. Globe, 39th Cong., 1st Sess. 2544-2545 (1866)`; appendix: `Cong. Globe App., ...`;
    the supplement (President Johnson's trial): `Cong. Globe, 40th Cong., 2d Sess. Supp. 4 (1868)`
    (`session`: the page's, when known; else the day's)"""
    found = session or session_of(day)
    if found is None:
        raise ValueError(f"no session on {day}")
    pages = first if first == last else f"{first}-{last}"
    return f"Cong. Globe{' App.' if appendix else ''}, {session_label(*found)} {'Supp. ' if supplement else ''}{pages} ({day.year})"


def _ranges(leaves: list[int]) -> str:
    out, start, prev = [], None, None
    for x in leaves:
        if start is None:
            start = prev = x
        elif x == prev + 1:
            prev = x
        else:
            out.append(f"{start}" if start == prev else f"{start}-{prev}")
            start = prev = x
    if start is not None:
        out.append(f"{start}" if start == prev else f"{start}-{prev}")
    return ", ".join(out)


register(GlobeSource())
# the same pages OCR'd by AI reading models from Congress.gov's session PDFs (the OCR trial), and
# those PDFs' own text layer; units come from scripts/import_ocr.py
for _name in ("globe-paddle", "globe-dots", "globe-pdftext"):
    register(GlobeSource(_name, imported=True))
