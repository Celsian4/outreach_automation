"""OCR text of scanned bound Record pages: page numbers, trimming, paragraphs and debates.

The text is a granule PDF's text layer (`pdftext.pdf_text`): one string per PDF page, joined
with "\\f", lines as pypdf gives them (no indentation, OCR errors and all).

- `page_numbers` reads the printed page of each PDF page from the running headers (`1873.
  CONGRESSIONAL RECORD. 3`, `4 CONGRESSIONAL RECORD. MARCH 6,`): every readable header votes
  for an offset (printed page minus PDF page index) and the pages of one granule are taken to
  be consecutive. No clear winner: no page numbers (never guessed). Where a clearly readable
  header disagrees, `page_map` takes it for a misread when the headers on both sides agree
  with each other (`887` between 836 and 838), re-anchors at it if the headers say
  unambiguously which pages are which (a plate, a skipped page), and refuses the unit
  otherwise.
- `trim` cuts the text a granule shares with its neighbours (the PDF's first and last pages
  are whole printed pages): what comes before the unit's own opening (`IN THE SENATE.` /
  `THURSDAY, March 6, 1873.`) and from the next unit's opening on. A day-level granule holding
  several chambers comes back in chamber sections; what can't be decided is kept and noted.
- `clean` gives paragraphs with their printed page (and page breaks inside them): running
  headers, page-number lines and signature marks (`LXXIX--255`) dropped, words broken at a
  line end rejoined (a hard hyphen kept where both halves stand alone in the unit and the
  joined form doesn't: `adjusted-service`), soft hyphens and control characters removed,
  everything else verbatim.
- `split_debates` starts a debate at each heading (a capitals line of 2-12 words, not a
  speaker); speaker turns (`Mr. SUMNER.`, `The VICE PRESIDENT.`) only start paragraphs. Text
  under no heading is cut into page-sized debates, so no word is lost.
"""
from __future__ import annotations

import difflib
import re
import statistics
from collections import Counter
from dataclasses import dataclass, field
from datetime import date
from typing import Collection, Sequence

from crecsearch.passages import Para

__all__ = ["PageMap", "Trim", "clean", "edge_marks", "is_heading", "is_speaker", "page_map", "page_numbers", "page_offset",
           "split_debates", "trim", "vocabulary"]

SOFT_HYPHEN = "­"
EDGE_LINES = 3          # running headers and page numbers are looked for in a page's first lines
SHORT_LINE = 0.8        # a line shorter than this share of the page's usual line can end a paragraph
RECORD_LIKE = 0.75      # a word this similar to RECORD (difflib ratio) is the header's (`RKCORD`)
CONGRESS_LIKE = 0.8     # letters this similar to CONGRESSIONAL, with a RECORD-like word: a header
MONTH_LIKE = 0.75       # a word this similar to a month's name is the header's date (`ITANUARY`)
MISREAD_SHARE = 0.5     # lone misread headers overridden: at most this share of their run's agreeing ones
MISREAD_WINDOW = 6      # misread headers are overridden together within a stretch of at most this many pages
CONFUSABLE_SUPPORT = 3  # ... only where at least this many agreeing headers (and two per misread) support the offset
DIGIT_JUMP = 100        # a reading this far or further from the implied page by a digit lost, added or
                        # replaced at its front (or its last digit lost) is a misread, never a skip
DAY_MAX = 31            # a header number this small, where the unit's pages run to DAY_PAGES or more,
DAY_PAGES = 100         # is the date's day (its month unreadable), never the page
PLATE_SHIFT = 2         # a reading this close to the implied page is a plausible skip/plate, never a misread
# digit pairs OCR confuses in the bound Record's running headers (letters for completeness: a
# reading is digits only today); a header reading that differs from the page its run implies
# only by these, digit for digit, is a misread
_CONFUSABLE = {frozenset(p) for p in ("71", "1l", "1I", "08", "09", "06", "0O", "56", "5S", "38", "2Z")}
_C0 = re.compile(r"[\x00-\x08\x0b\x0e-\x1f]")  # C0 controls except \t \n \f
_MONTHS = ("JANUARY", "FEBRUARY", "MARCH", "APRIL", "MAY", "JUNE", "JULY", "AUGUST", "SEPTEMBER",
           "OCTOBER", "NOVEMBER", "DECEMBER")
_WEEKDAY = r"(?:MONDAY|TUESDAY|WEDNESDAY|THURSDAY|FRIDAY|SATURDAY|SUNDAY)"
_DAY = (rf"{_WEEKDAY}\W+({'|'.join(_MONTHS)})\W*(\d{{1,2}})\W+(\d{{4}})\W*$")
_DAY_LINE = re.compile(rf"^\W*{_DAY}")
_CHAMBER_DAY_LINE = re.compile(rf"^\W*(?:IN THE )?(SENATE|HOUSE OF REPRESENTATIVES)\W+{_DAY}")
_CHAMBER_LINES = {"SENATE": "senate", "IN THE SENATE": "senate",
                  "HOUSE OF REPRESENTATIVES": "house", "IN THE HOUSE OF REPRESENTATIVES": "house",
                  "EXTENSIONS OF REMARKS": "extensions"}
_DATELESS = {"extensions"}  # openings with no day line under them
_HEADER_WORDS = ("CONGRESSIO", "NGRESSIONA", "ONGRESSION", "GRESSIONAL")
_SIGNATURE = re.compile(r"^\W*[LXVIC]{1,8}\W*[-—–]+\W*\d{1,4}\W*$")  # `LXXIX--255`
_BARE_NUMBER = re.compile(r"^\W*(\d{1,5})\W*$")
_EDGE_PUNCT = ".,-·'\"•_:;`’‘~"
# a speaker turn: `Mr. SUMNER.`, `Mr. STEW ART.`, `Mr. REED of New York.`, `The VICE-PRESIDENT.`,
# `The PRESIDENT pro tempore.` (also in capitals: `MR. SUMNER.`); the name has two capitals
_SPEAKER = re.compile(
    r"^\W{0,2}(?:(?:Mr|MR|Mrs|MRS|Ms|MS|Miss|MISS|Messrs|MESSRS|Dr|DR)\.\s*"
    r"[A-Z][A-Za-z'’\-]*[A-Z][A-Za-z'’\-]*(?:\s+[A-Z][A-Z'’\-]+)*"
    r"(?:,?\s+of\s+[A-Z][a-z]+(?:\s+[A-Z][a-z]+)?)?"
    r"|(?:The|THE)\s+(?:VICE[\s-]*PRESIDENT|PRESIDENT|SPEAKER|CHAIRMAN|PRESIDING\s+OFFICER|"
    r"ACTING\s+PRESIDENT|CLERK|SECRETARY)[^.]{0,30})\s*[.:]")
_TERMINAL = re.compile(r"[.?!:;][\"'”’)\]]*$")
_TRAILING_JUNK = " '·•,`\"‘’"


# ---- page numbers ----------------------------------------------------------------------------
def _lines(page: str) -> list[str]:
    return page.split("\n")


def _has_alnum(line: str) -> bool:
    return any(c.isalnum() for c in line)


def _record_like(word: str) -> bool:
    return difflib.SequenceMatcher(None, word, "RECORD").ratio() >= RECORD_LIKE


def _congress_like(upper: str) -> bool:
    """Some 13 letters of `upper` (a line's capitals, nothing else) read about CONGRESSIONAL
    (`CONGRSSIONAL`, `CONGEESSIONAL`, `CONGRESFFIONAT`)."""
    return any(difflib.SequenceMatcher(None, upper[i:i + 13], "CONGRESSIONAL").ratio() >= CONGRESS_LIKE
               for i in range(max(1, len(upper) - 9)))


def _is_running_header(line: str) -> bool:
    """`1873. CONGRESSIONAL RECORD. 3`, OCR damage and all: mostly capitals, a CONGRESSIONAL-like
    word, and a RECORD-like word (`RECORP`, `RKCORD`) or a number as its first or last token (a
    body heading at a page's top, `CONGRESSIONAL REAPPORTIONMENT.`, has neither). A title too
    garbled for the CONGRESSIONAL test (`CONGR~SSIONAL`) passes with a RECORD-like word."""
    letters = [c for c in line if c.isalpha()]
    if not letters or len(line) > 90:
        return False
    if sum(c.islower() for c in letters) > 0.25 * len(letters):
        return False
    upper = re.sub(r"[^A-Z]", "", line.upper())
    record = any(_record_like(w) for w in re.findall(r"[A-Z]+", line.upper()))
    if not any(w in upper for w in _HEADER_WORDS):
        return record and _congress_like(upper)
    tokens = line.split()
    if any(c.isdigit() for c in tokens[0] + tokens[-1]):
        return True
    return record


def _edge_lines(lines: list[str]) -> list[int]:
    """Indexes of a page's first EDGE_LINES lines that carry text."""
    out = []
    for i, line in enumerate(lines):
        if _has_alnum(line):
            out.append(i)
            if len(out) == EDGE_LINES:
                break
    return out


def _number(token: str) -> int | None:
    t = token.strip(_EDGE_PUNCT)
    return int(t) if t.isdigit() and len(t) <= 5 else None


def _month_like(token: str) -> bool:
    """A month's name, OCR damage and all (`JAN.`, `lJANUARY`, `ITANUARY`, `g-ANUARY`)."""
    letters = re.sub(r"[^A-Za-z]", "", token).upper()
    if len(letters) < 3:
        return False
    return any(m.startswith(letters[:3]) or difflib.SequenceMatcher(None, letters, m).ratio() >= MONTH_LIKE
               for m in _MONTHS)


def _is_year(n: int, year: int | None) -> bool:
    """`n` is the volume's year, or the year with one digit added by the OCR (`18174` for 1874).
    Only asked of a header's first number with no date at its right, where odd pages print
    the year; a true page there that close to the year is not expected."""
    if year is None:
        return False
    a, y = str(n), str(year)
    return a == y or (len(a) == len(y) + 1 and any(a[:k] + a[k + 1:] == y for k in range(len(a))))


def _header_numbers(line: str, year: int | None) -> list[tuple[int, str]]:
    """(number, side) candidates for the printed page in a running header, by its layout: even
    pages `page TITLE MONTH day`, odd pages `year TITLE page`. Tokens with no letter or digit
    (`.`, `·`) are OCR debris and skipped. The first token (`left`) unless it is the volume's
    `year` with no date at the right (an odd page's year, its page number maybe lost); the last
    (`right`) unless it follows a month's name (the day). With both, only those on their
    page's side are kept, then the year is dropped while another remains."""
    tokens = [t for t in line.split() if _has_alnum(t)]
    found: list[tuple[int, str]] = []
    if not tokens:
        return found
    last = _number(tokens[-1]) if len(tokens) > 1 else None
    day = last is not None and len(tokens) > 2 and _month_like(tokens[-2])
    dated = day or (len(tokens) > 1 and _month_like(tokens[-1]))  # (the day itself lost)
    n = _number(tokens[0])
    if n is not None and not (_is_year(n, year) and not dated):
        found.append((n, "left"))
    if last is not None and not day:
        found.append((last, "right"))
    if len(found) == 2:
        found = [(n, side) for n, side in found if (n % 2 == 0) == (side == "left")] or found
        if year is not None and len(found) == 2:
            found = [c for c in found if not _is_year(c[0], year)] or found
    return found


def _page_votes(pages: Sequence[str], year: int | None) -> list[list[tuple[int, bool]]]:
    """Per PDF page, (printed page, sided) read from its edge lines: running-header numbers
    (sided: an even number at the header's left or an odd one at its right) and bare numbers
    (never sided)."""
    out = []
    for page in pages:
        lines = _lines(page)
        found: list[tuple[int, bool]] = []
        for k in _edge_lines(lines):
            line = lines[k].strip()
            if _is_running_header(line):
                found += [(n, (n % 2 == 0) == (side == "left")) for n, side in _header_numbers(line, year)]
            else:
                m = _BARE_NUMBER.match(line)
                if m:
                    found.append((int(m.group(1)), False))
        out.append(found)
    return out


def page_offset(pages: Sequence[str], year: int | None = None) -> int | None:
    """printed page - PDF page index, by majority of the running headers' numbers; None when
    it can't be told: the winner needs two votes and no rival with two, or (alone in the unit)
    one vote on its page's side (even numbers at the left of a header, odd at the right)."""
    votes: Counter[int] = Counter()
    sided: list[bool] = []
    for i, found in enumerate(_page_votes(pages, year)):
        for n, on_side in found:
            votes[n - i] += 1
            sided.append(on_side)
    if not votes:
        return None
    (best, n1), *rest = votes.most_common(2) + [(None, 0)]
    n2 = rest[0][1]
    if n1 >= 2 and n2 < 2:
        offset = best
    elif n1 == 1 and len(sided) == 1 and sided[0]:
        offset = best
    else:
        return None
    return offset if offset >= 1 else None


@dataclass(frozen=True)
class PageMap:
    """The printed page of each PDF page (all None when refused), why it was refused (None:
    usable), and the re-anchors made (one note each, for the log)."""
    numbers: list[str | None]
    reason: str | None = None
    notes: tuple[str, ...] = ()


@dataclass
class _Run:
    offset: int
    pages: list[int]                                                   # agreeing clear headers
    misread: list[tuple[int, int]] = field(default_factory=list)  # (PDF page, reading) overridden


def _runs(clear: list[tuple[int, int]]) -> list[_Run]:
    """Each run of consecutive clear readings (page, number) with one offset, in PDF order."""
    runs: list[_Run] = []
    for i, n in clear:
        if runs and runs[-1].offset == n - i:
            runs[-1].pages.append(i)
        else:
            runs.append(_Run(n - i, [i]))
    return runs


def _override_misreads(runs: list[_Run]) -> list[_Run]:
    """A lone clear reading whose nearest clear readings on both sides agree with each other
    is a misread (`887` between 836 and 838): consecutive pages can't leave a run and come
    back to it, while a plate or a skipped page moves every page after it. Its run is joined
    to the run around it, the reading kept as overridden."""
    out: list[_Run] = []
    for run in runs:
        out.append(run)
        while (len(out) >= 3 and len(out[-2].pages) == 1 and not out[-2].misread
               and out[-3].offset == out[-1].offset):
            a, x, b = out[-3:]
            out[-3:] = [_Run(a.offset, a.pages + b.pages,
                             a.misread + [(x.pages[0], x.pages[0] + x.offset)] + b.misread)]
    return out


def _confusable(reading: int, implied: int) -> bool:
    """`reading` is `implied` misread: the same digit count, every differing digit an
    OCR-confusable pair (7697 read `1691`), and not within PLATE_SHIFT (121 for 120 could be a
    page truly skipped)."""
    a, b = str(reading), str(implied)
    if len(a) != len(b) or a == b or abs(reading - implied) <= PLATE_SHIFT:
        return False
    return all(x == y or frozenset((x, y)) in _CONFUSABLE for x, y in zip(a, b))


def _digit_misread(reading: int, implied: int) -> bool:
    """`reading` is `implied` misread: `_confusable`, or at least DIGIT_JUMP away by one of the
    misreads the bound Record's scans show (1933-1940): one or two leading digits lost (`205`
    for 7205, `50` for 4550), the leading digit read as another (`1336` for 4336), a digit added
    at either end (`17806` for 7806, `54271` for 5427), or the last digit lost (`383` for 3837);
    at least two digits are left. A page truly skipped or a plate moves the numbering by a few
    pages, never like this."""
    if _confusable(reading, implied):
        return True
    a, b = str(reading), str(implied)
    if a == b or len(a) < 2 or abs(reading - implied) < DIGIT_JUMP:
        return False
    return (a in (b[1:], b[2:], b[:-1]) or a[1:] == b or a[:-1] == b
            or (len(a) == len(b) and a[1:] == b[1:]))


def _override_digit_misreads(runs: list[_Run]) -> list[_Run]:
    """Clear readings that are each `_digit_misread` of the page implied by the runs beside them
    are misreads, together within a stretch of at most MISREAD_WINDOW pages (one or more runs;
    a reading inside the stretch that agrees with the offset is kept as agreeing): at a unit's
    edge (the one run beside the stretch) or between two runs of one offset, when the runs
    beside it hold at least CONFUSABLE_SUPPORT agreeing headers and two per misread. Joined into
    that run, the readings kept as overridden. Runs before `_override_misreads`, so its lone
    misreads are taken from the runs this leaves."""
    changed = True
    while changed:
        changed = False
        for j in range(len(runs)):
            for k in range(1, len(runs) - j + 1):
                xs = runs[j:j + k]
                if xs[-1].pages[-1] - xs[0].pages[0] + 1 > MISREAD_WINDOW:
                    break
                before = runs[j - 1] if j > 0 else None
                after = runs[j + k] if j + k < len(runs) else None
                sides = [r for r in (before, after) if r is not None]
                if not sides or len({r.offset for r in sides}) > 1:
                    continue  # alone, or between runs that disagree
                off = sides[0].offset
                agree = [i for x in xs if x.offset == off for i in x.pages]
                mis = [(i, i + x.offset) for x in xs if x.offset != off for i in x.pages]
                if not mis or any(x.misread for x in xs):
                    continue
                if sum(len(r.pages) for r in sides) < max(CONFUSABLE_SUPPORT, 2 * len(mis)):
                    continue
                if not all(_digit_misread(n, i + off) for i, n in mis):
                    continue
                pages = sorted([i for r in sides for i in r.pages] + agree)
                merged = _Run(off, pages,
                              (before.misread if before else []) + mis + (after.misread if after else []))
                runs = runs[:j - (before is not None)] + [merged] + runs[j + k + (after is not None):]
                changed = True
                break
            if changed:
                break
    return runs


def _drop_days(sided: list[list[int]]) -> list[list[int]]:
    """Header numbers of at most DAY_MAX dropped where the unit's clearly read pages (their
    median) run to DAY_PAGES or more: an even page whose number is lost and whose month is
    unreadable shows only the day at its header's right, where an odd page's number goes
    (`19` in a section of pages 4000-4040). The page is then read as having no number, cited
    by the pages around it."""
    clear = sorted(n for c in sided for n in c)
    if not clear or clear[len(clear) // 2] < DAY_PAGES:
        return sided
    return [[n for n in c if n > DAY_MAX] for c in sided]


def _fits(run: _Run, i: int, candidates: list[int]) -> bool:
    return any(n - i == run.offset for n in candidates)


def page_map(text: str, year: int | None = None) -> PageMap:
    """Read the printed pages: one offset by majority (`page_offset`) while every clearly
    readable header (a sided number) agrees with it; otherwise piecewise, from the clear
    headers alone, re-anchoring where they move. A lone clear header between clear headers
    that agree with each other is a misread and overridden by their offset (noted), while at
    most MISREAD_SHARE of the run's agreeing headers are; headers that differ from the offset
    beside them by OCR-confusable digits or a digit lost, added or replaced at the front
    (`_digit_misread`) are misreads too, within a stretch of MISREAD_WINDOW pages and at a
    unit's edge as well (`_override_digit_misreads`); a header with two sided numbers
    (ambiguous) is one of them if one fits the run around it, else read as no number. Then
    each run of agreeing clear headers needs two of them, a printed page skipped is a jump
    with no page between, and unnumbered inserts (plates) are as many header-less pages
    between as the numbering falls back (each cited as the page before it). Anything else (a
    lone disagreeing header at a unit's edge or between runs that disagree, too many misreads,
    an ambiguous header between runs) is refused, never cited with a page the code knows may
    be wrong."""
    pages = _strip_controls(text).split("\f")
    none = [None] * len(pages)
    offset = page_offset(pages, year)
    sided = _drop_days([sorted({n for n, on_side in found if on_side})
                        for found in _page_votes(pages, year)])
    if offset is not None and all(not c or i + offset in c for i, c in enumerate(sided)):
        return PageMap([str(i + offset) for i in range(len(pages))])
    if not any(sided):
        return PageMap(none, "no printed page number could be read from the running headers")
    runs = _override_misreads(
        _override_digit_misreads(_runs([(i, c[0]) for i, c in enumerate(sided) if len(c) == 1])))
    notes = []
    for i, c in enumerate(sided):
        if len(c) < 2:
            continue
        inside = [r for r in runs if r.pages[0] < i < r.pages[-1]]
        before = [r for r in runs if r.pages[-1] < i][-1:]
        after = [r for r in runs if r.pages[0] > i][:1]
        if inside:
            if not _fits(inside[0], i, c):
                notes.append(f"PDF page {i + 1}'s running header is ambiguous ({c}) and fits "
                             f"neither; cited as page {i + inside[0].offset} by the pages around it")
        elif not (before or after) or not any(all(n - i == r.offset for r in before + after) for n in c):
            return PageMap(none, f"PDF page {i + 1}'s running header is ambiguous ({c})")
    for run in runs:
        if len(run.pages) < 2:
            i = run.pages[0]
            return PageMap(none, f"PDF page {i + 1}'s running header reads {i + run.offset}, "
                                 f"which the other pages' headers don't confirm")
        # (digit misreads can't be the truth in a run of consecutive pages; their own pass
        # already asked two agreeing headers per misread)
        loose = [(i, n) for i, n in run.misread if not _digit_misread(n, i + run.offset)]
        if len(loose) > MISREAD_SHARE * len(run.pages):
            return PageMap(none, f"the running headers of PDF pages "
                                 f"{', '.join(str(i + 1) for i, _ in run.misread)} disagree with the "
                                 f"pages around them, too many to take for misreads")
        for i, n in run.misread:
            implied = i + run.offset
            why = ("OCR-confusable digits, a misread" if _confusable(n, implied)
                   else "a digit lost, added or replaced, a misread" if _digit_misread(n, implied)
                   else "a misread")
            notes.append(f"PDF page {i + 1}'s running header reads {n}, but the pages around it "
                         f"read as page {i + run.offset}; cited as {i + run.offset} ({why})")
    out = [runs[0].offset + i for i in range(runs[0].pages[-1] + 1)]
    for prev, nxt in zip(runs, runs[1:]):
        off, new = prev.offset, nxt.offset
        gap = nxt.pages[0] - prev.pages[-1] - 1  # header-less pages between the two runs
        if new > off and gap == 0:
            notes.append(f"printed pages {out[-1] + 1}-{nxt.pages[0] + new - 1} are not in the scan; "
                         f"PDF page {nxt.pages[0] + 1} on is cited by its header")
        elif new < off and gap == off - new:
            notes.append(f"PDF page{'s' if gap > 1 else ''} {prev.pages[-1] + 2}"
                         f"{f'-{nxt.pages[0]}' if gap > 1 else ''} {'carry' if gap > 1 else 'carries'} no printed number (a plate); "
                         f"cited as page {out[-1]}; PDF page {nxt.pages[0] + 1} on is cited by its header")
        else:
            return PageMap(none, f"the running headers move from page {out[-1]} (PDF page "
                                 f"{prev.pages[-1] + 1}) to {nxt.pages[0] + new} (PDF page "
                                 f"{nxt.pages[0] + 1}) in a way that doesn't say which pages are which")
        out += [out[-1]] * gap
        out += [new + i for i in range(nxt.pages[0], nxt.pages[-1] + 1)]
    last = runs[-1].offset
    out += [last + i for i in range(len(out), len(pages))]
    return PageMap([str(n) for n in out], None, tuple(notes))


def page_numbers(text: str, year: int | None = None) -> list[str | None]:
    """The printed page of each PDF page ("\\f"-separated), all None if it can't be told."""
    return page_map(text, year).numbers


# ---- trimming the neighbours' text ---------------------------------------------------------
@dataclass(frozen=True)
class Opening:
    page: int
    line: int
    chamber: str
    day: date | None


@dataclass(frozen=True)
class Trim:
    text: str
    start_found: bool
    end_found: bool
    chamber: str | None  # the chamber of the opening found (None if none was)
    # (chamber, text) of each chamber section of the unit's own text, in order, each with
    # every PDF page ("\f") and only its own lines: one, unless a unit of no given chamber (a
    # day-level granule) holds several chambers' openings of its day
    segments: tuple[tuple[str | None, str], ...] = ()
    end_lines: int = 0          # lines carrying text cut at the end (the next unit's)
    end_page: int | None = None  # the PDF page (from 0) the end cut starts on
    notes: tuple[str, ...] = ()  # what couldn't be decided (all text kept), for the log
    # where the unit's own text runs, as (PDF page, line) from 0: from `begin` up to `stop`
    # (excluded; None: to the end), for a viewer showing what was cut
    begin: tuple[int, int] = (0, 0)
    stop: tuple[int, int] | None = None


def _norm(line: str) -> str:
    return " ".join(re.sub(r"[^A-Z]", " ", line.upper()).split())


# an Extensions item's byline above `IN THE HOUSE OF REPRESENTATIVES` / a date: `HON. JOHN DOE`,
# `OF NEW YORK` (not a chamber's opening)
_BYLINE = re.compile(r"^\W*(?:HON\.?\s+\S|OF(?:\s+[A-Z][A-Z.'’]*)+\W*$)")


def _byline_above(lines: list[str], i: int) -> bool:
    above = [line.strip() for line in lines[max(0, i - 3):i] if _has_alnum(line)][-2:]
    return any(_BYLINE.match(line) for line in above)


def _openings(pages: list[list[str]], which: Sequence[int]) -> list[Opening]:
    """Chamber openings on the given PDF pages: a line `SENATE—Tuesday, March 19, 1991`, or a
    chamber line (`IN THE SENATE.`, `HOUSE OF REPRESENTATIVES`) with a day line (`THURSDAY,
    March 6, 1873.`) as the next line carrying text, unless under an Extensions byline (`HON.
    JOHN DOE` / `OF NEW YORK`); `EXTENSIONS OF REMARKS` alone."""
    out = []
    for p in which:
        lines = pages[p]
        for i, line in enumerate(lines):
            upper = line.upper().strip()
            m = _CHAMBER_DAY_LINE.match(upper)
            if m:
                out.append(Opening(p, i, _CHAMBER_LINES[m.group(1)], _day_from(m, 1)))
                continue
            chamber = _CHAMBER_LINES.get(_norm(line))
            if chamber is None:
                continue
            if chamber in _DATELESS:
                out.append(Opening(p, i, chamber, None))
                continue
            if _byline_above(lines, i):
                continue
            for nxt in lines[i + 1:i + 3]:
                if _has_alnum(nxt):
                    d = _DAY_LINE.match(nxt.upper().strip())
                    if d:
                        out.append(Opening(p, i, chamber, _day_from(d, 0)))
                    break
    return out


def _day_from(m: re.Match, first: int) -> date | None:
    month, day, year = m.group(first + 1), m.group(first + 2), m.group(first + 3)
    try:
        return date(int(year), _MONTHS.index(month) + 1, int(day))
    except ValueError:
        return None


def _region(pages: list[list[str]], start: tuple[int, int], stop: tuple[int, int]) -> str:
    """The lines from (page, line) `start` to `stop` (excluded), every page kept ("\f")."""
    out = []
    for p, lines in enumerate(pages):
        lo = 0 if p > start[0] else (start[1] if p == start[0] else len(lines))
        hi = len(lines) if p < stop[0] else (stop[1] if p == stop[0] else 0)
        out.append("\n".join(lines[lo:max(lo, hi)]))
    return "\f".join(out)


def _start(own_dated: list[Opening], own_dateless: list[Opening], n: int,
           notes: list[str]) -> Opening | None:
    """The unit's opening: the first dated one of its day; else (`EXTENSIONS OF REMARKS`,
    undated) the last on the first page holding one (earlier ones open the previous unit's
    section: the unit's own text runs on past that page). Undecidable (a one-page unit with
    two, or one on each of the first two pages): the first, keeping everything, noted."""
    if own_dated:
        return own_dated[0]
    if not own_dateless:
        return None
    first_page = own_dateless[0].page
    on_page = [o for o in own_dateless if o.page == first_page]
    label = _LABELS[on_page[0].chamber]
    if len(on_page) > 1 and n == 1:
        notes.append(f"{len(on_page)} {label} lines on its only page; which opens this unit "
                     f"can't be told, so its text is kept from the first")
        return on_page[0]
    later = [o for o in own_dateless if o.page != first_page]
    if later:
        notes.append(f"{label} lines on PDF pages {first_page + 1} and {later[0].page + 1}; "
                     f"its text is kept from the first")
        return on_page[0]
    return on_page[-1]


_LABELS = {"senate": "SENATE", "house": "HOUSE OF REPRESENTATIVES",
           "extensions": "EXTENSIONS OF REMARKS"}


def trim(text: str, chamber: str | None, day: date) -> Trim:
    """The unit's own text: from its opening (chamber `chamber`, None for any, on `day`) found
    on the first two PDF pages, to the next unit's opening on the last two. An end not found
    keeps the rest; a start not found keeps everything before. Page count ("\f") is kept.

    A unit of no given chamber (a day-level granule) may hold several chambers: each opening
    of its day (or `EXTENSIONS OF REMARKS`) of another chamber than the one before starts a
    segment of that chamber, and only an opening of another day ends it. A unit of a given
    chamber ends at any opening but its own; a repeated undated opening of its own
    (`EXTENSIONS OF REMARKS`, a header line on its own, say) doesn't end it (noted)."""
    pages = [_lines(p) for p in _strip_controls(text).split("\f")]
    n = len(pages)
    found = _openings(pages, range(n))
    mine = [o for o in found if o.page < 2 and (chamber is None or o.chamber == chamber)]
    notes: list[str] = []
    start = _start([o for o in mine if o.day == day],
                   [o for o in mine if o.day is None and o.chamber in _DATELESS], n, notes)
    begin = (start.page, start.line) if start is not None else (0, 0)
    found_chamber = start.chamber if start is not None else None
    # (with no start found, the first page may hold the previous unit's opening: not an end)
    later = [o for o in found if (o.page, o.line) > begin and (start is not None or o.page >= 1)]
    segments: list[tuple[tuple[int, int], str | None]] = [(begin, found_chamber or chamber)]
    end = None
    for o in later:
        current = segments[-1][1]
        if chamber is None and start is not None:  # a day-level unit: maybe several chambers
            if o.day is not None and o.day != day:
                if o.page >= n - 2:
                    end = o
                    break
                notes.append(f"an opening of {o.chamber} on {o.day} on PDF page {o.page + 1}, "
                             f"inside the unit; kept")
            elif o.chamber != current:
                segments.append(((o.page, o.line), o.chamber))
            continue
        if o.page < n - 2:
            continue  # the next unit's opening is on the last two pages
        if o.chamber == (found_chamber or chamber) and o.day in (day, None):
            if o.day is None:
                notes.append(f"a repeated {_LABELS[o.chamber]} line on PDF page {o.page + 1}; "
                             f"not taken as the next unit's opening, its text kept")
            continue
        end = o
        break
    stop = (end.page, end.line) if end is not None else (n, 0)
    end_lines = 0
    if end is not None:
        end_lines = sum(1 for line in pages[end.page][end.line:] if _has_alnum(line))
        end_lines += sum(1 for p in pages[end.page + 1:] for line in p if _has_alnum(line))
    bounds = [b for b, _ in segments[1:]] + [stop]
    return Trim(_region(pages, begin, stop), start is not None, end is not None, found_chamber,
                tuple((ch, _region(pages, b, nxt)) for (b, ch), nxt in zip(segments, bounds)),
                end_lines, end.page if end is not None else None, tuple(notes), begin,
                (end.page, end.line) if end is not None else None)


# ---- paragraphs ------------------------------------------------------------------------------
def _strip_controls(text: str) -> str:
    return _C0.sub("", text.replace("\r\n", "\n").replace("\r", "\n"))


def is_speaker(line: str) -> bool:
    """A speaker turn starts the line: `Mr. SUMNER.`, `Mr. FERRY, of Connecticut.`, `The VICE
    PRESIDENT.`, `The PRESIDENT pro tempore.`"""
    return _SPEAKER.match(line.strip()) is not None


def _caps(line: str) -> bool:
    letters = [c for c in line if c.isalpha()]
    return (len(letters) >= 4 and sum(c.isupper() for c in letters) >= 0.85 * len(letters)
            and not is_speaker(line))


def is_heading(text: str) -> bool:
    """A subject heading: capitals, 2-12 words, at least two of three letters or more, not a
    speaker, not ending in a comma or colon (a letterhead, an address, a quoted document's
    caption), not a name with an initial (`FRANKLIN D. ROOSEVELT.`, a signature)."""
    words = text.split()
    if not 2 <= len(words) <= 12 or not _caps(text) or text.rstrip()[-1:] in (",", ":"):
        return False
    if len(words) <= 4 and any(re.fullmatch(r"[A-Z0-9]\.", w) for w in words):
        return False
    return sum(1 for w in words if re.search(r"[A-Za-z]{3}", w)) >= 2


def edge_marks(lines: list[str], printed: str | None) -> dict[int, str]:
    """{line index: why it is dropped} for the lines `clean` drops from a page: its running
    header ("running head"), page-number line ("page number"), signature mark ("signature
    mark") and the OCR debris (lines with no letter or digit, "debris") at its top and bottom."""
    marks: dict[int, str] = {}
    for k in _edge_lines(lines):
        line = lines[k].strip()
        m = _BARE_NUMBER.match(line)
        if _is_running_header(line):
            marks[k] = "running head"
        elif m and printed is not None and m.group(1) == printed:
            marks[k] = "page number"
    tail = [i for i, line in enumerate(lines) if _has_alnum(line) and i not in marks][-2:]
    for k in tail:
        if _SIGNATURE.match(lines[k].strip()):
            marks[k] = "signature mark"
    body = [i for i, line in enumerate(lines) if _has_alnum(line) and i not in marks]
    first, last = (body[0], body[-1]) if body else (len(lines), -1)
    for i, line in enumerate(lines):
        if (i < first or i > last) and i not in marks and line.strip():
            marks[i] = "debris"
    return marks


def _drop_edges(lines: list[str], printed: str | None) -> list[str]:
    """A page's lines without its running header, page-number line, signature mark and the
    OCR debris (lines with no letter or digit) at its top and bottom."""
    marks = edge_marks(lines, printed)
    keep = ["" if i in marks else line for i, line in enumerate(lines)]
    first = next((i for i, line in enumerate(keep) if _has_alnum(line)), len(keep))
    last = max((i for i, line in enumerate(keep) if _has_alnum(line)), default=-1)
    return [line for line in keep[first:last + 1]]


_WORD = re.compile(r"[A-Za-z]+")


def vocabulary(text_or_pages: str | Sequence[Sequence[str]],
               pages: Sequence[str | None] | None = None) -> set[str]:
    """The unit's words (lower case, split at hyphens and other non-letters), without the
    halves of words broken at a line end (the last word of a line ending in a hyphen or a soft
    hyphen, the first word of the line after it): the words `_joint` asks about. Given text
    ("\\f" between pages), it is read as `clean` reads it, without each page's running header,
    page number and debris (`pages`: the printed page numbers, default none known), so a word
    broken across a page break pairs its halves."""
    if isinstance(text_or_pages, str):
        raw = _strip_controls(text_or_pages).split("\f")
        nums = list(pages) if pages is not None else [None] * len(raw)
        text_or_pages = [_drop_edges(_lines(p), nums[i]) for i, p in enumerate(raw)]
    out: set[str] = set()
    broken = False
    for lines in text_or_pages:
        for line in lines:
            body = line.strip()
            tokens = body.replace(SOFT_HYPHEN, "\0").split()
            if not tokens:
                broken = False
                continue
            ends_broken = body.endswith(("-", SOFT_HYPHEN))
            if broken:
                tokens = tokens[1:]
            if ends_broken:
                tokens = tokens[:-1]
            for t in tokens:
                out.update(w.lower() for w in _WORD.findall(t.replace("\0", "")))
            broken = ends_broken
    return out


def _keep_hyphen(left: str, right: str, words: Collection[str]) -> bool:
    """Ruling I: a line-end hyphen between `left` and `right` is kept when both halves appear as
    standalone words in the unit and the joined form does not (a compound, `adjusted-service`;
    an OCR'd dash, `assembly-on`); joined otherwise (`consti-tution`)."""
    joined = (left + right).lower()
    if joined in words:
        return False
    return left.lower() in words and right.lower() in words


def _joint(prev: str, nxt: str, soft: bool, words: Collection[str]) -> tuple[str, str]:
    """(prev, joint) for joining `nxt` after `prev`: a soft-hyphen line end joins directly; a
    hyphen between letters before a lower-case letter is joined without the hyphen unless
    `_keep_hyphen` keeps it; any other line-end hyphen is kept, with no space; else one space."""
    if soft:
        return prev, ""
    if prev.endswith("-") and len(prev) > 1 and prev[-2] != " ":
        if prev[-2].isalpha() and nxt[:1].islower():
            left = re.search(r"[A-Za-z]*-$", prev).group(0)[:-1]
            right = re.match(r"[A-Za-z]*", nxt).group(0)
            if not _keep_hyphen(left, right, words):  # `consti-tution`
                return prev[:-1], ""
        return prev, ""
    return prev, " "


def clean(text: str, pages: Sequence[str | None] | None = None, *,
          year: int | None = None, words: Collection[str] | None = None) -> list[Para]:
    """Paragraphs of OCR text ("\\f" between PDF pages), each with its printed page (`pages`,
    default read from the running headers; None where unknown) and the page breaks inside it.
    A paragraph ends at a blank line, after a short line ending a sentence, before a speaker
    turn, and around a run of capitals lines (a heading, kept whole; a day line `TUESDAY,
    MARCH 19, 1935` ends such a run). `words`: the unit's `vocabulary` for line-end hyphens
    (default: this text's)."""
    raw_pages = _strip_controls(text).split("\f")
    if pages is None:
        pages = page_numbers(text, year)
    if len(pages) != len(raw_pages):
        raise ValueError(f"{len(pages)} page numbers for {len(raw_pages)} pages")
    page_lines = [_drop_edges(_lines(p), pages[i]) for i, p in enumerate(raw_pages)]
    if words is None:
        words = vocabulary(page_lines)

    paras: list[Para] = []
    parts: list[str] = []
    size = 0
    start_page: str | None = None
    breaks: list[tuple[int, str]] = []
    cur_page: str | None = None
    prev_kind = None  # "caps", "day" (a day line closing a caps run), "speaker-label", "text"
    ended = True      # the paragraph so far ended (short line ending a sentence, blank line)
    soft = False      # the line before ended with a soft hyphen

    def close() -> None:
        nonlocal size
        if parts:
            paras.append(Para("".join(parts), start_page, tuple(breaks)))
        parts.clear()
        size = 0

    for p, lines in enumerate(page_lines):
        page = pages[p]
        lengths = [len(x.strip()) for x in lines if x.strip()]
        usual = statistics.median(lengths) if lengths else 0
        for raw_line in lines:
            line = raw_line.strip()
            if not line:
                ended = True
                continue
            soft_next = line.endswith(SOFT_HYPHEN)
            line = line.replace(SOFT_HYPHEN, "")
            if not line:
                continue
            caps = _caps(line)
            day_line = bool(_DAY_LINE.match(line.upper()))
            speaker = is_speaker(line)
            if caps:
                kind = "day" if day_line else "caps"
                new = prev_kind != "caps"
            else:
                kind = "speaker-label" if speaker and _SPEAKER.fullmatch(line) else "text"
                new = (prev_kind in ("caps", "day") or speaker
                       or (ended and prev_kind != "speaker-label" and not soft))
            if parts and not new:
                last, joint = _joint(parts[-1], line, soft, words)
                size -= len(parts[-1]) - len(last)
                parts[-1] = last
                if page != cur_page:
                    breaks.append((size + len(joint), page))
                    cur_page = page
                parts.append(joint + line)
                size += len(joint) + len(line)
            else:
                close()
                parts.append(line)
                size, start_page, breaks, cur_page = len(line), page, [], page
            body = line.rstrip(_TRAILING_JUNK)
            ended = (kind in ("caps", "day")
                     or (bool(_TERMINAL.search(body)) and len(line) < SHORT_LINE * usual))
            prev_kind, soft = kind, soft_next
    close()
    return paras


# ---- debates ---------------------------------------------------------------------------------
def _split_at_pages(para: Para) -> list[Para]:
    """A paragraph cut where each later page begins (at the end of a word broken across the
    break), each piece on its own page."""
    if not para.breaks or para.page is None:
        return [para]
    out, text, start, page = [], para.text, 0, para.page
    for off, pg in para.breaks:
        cut = off
        while cut < len(text) and not text[cut].isspace() and cut > 0 and not text[cut - 1].isspace():
            cut += 1  # a word joined across the break stays on the earlier page
        piece = text[start:cut].strip()
        if piece:
            out.append(Para(piece, page))
        start, page = cut, pg
    piece = text[start:].strip()
    if piece:
        out.append(Para(piece, page))
    return out


def _by_page(paras: list[Para]) -> list[tuple[str, list[Para]]]:
    groups: list[tuple[str, list[Para]]] = []
    current = object()
    for para in paras:
        for piece in _split_at_pages(para):
            if piece.page != current:
                groups.append(("", []))
                current = piece.page
            groups[-1][1].append(piece)
    return groups


def split_debates(paras: list[Para]) -> list[tuple[str, list[Para]]]:
    """(heading, paragraphs) per debate. A heading paragraph starts a debate (and is its first
    paragraph); headings with nothing between them join, the last naming the debate. Text
    before the first heading, or in a unit with none, becomes one debate per page, heading ""."""
    out: list[tuple[str, list[Para]]] = []
    lead: list[Para] = []
    heading: str | None = None
    body: list[Para] = []
    only_headings = False
    for para in paras:
        if is_heading(para.text):
            if heading is not None and only_headings:
                heading = " ".join(para.text.split())
                body.append(para)
                continue
            if heading is not None:
                out.append((heading, body))
            heading, body, only_headings = " ".join(para.text.split()), [para], True
        elif heading is None:
            lead.append(para)
        else:
            body.append(para)
            only_headings = False
    if heading is not None:
        out.append((heading, body))
    return _by_page(lead) + out
