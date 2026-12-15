"""OCR text of scanned bound Record pages: page numbers, trimming, paragraphs and debates.

The text is a granule PDF's text layer (`pdftext.pdf_text`): one string per PDF page, joined
with "\\f", lines as pypdf gives them (no indentation, OCR errors and all).

- `page_numbers` reads the printed page of each PDF page from the running headers (`1873.
  CONGRESSIONAL RECORD. 3`, `4 CONGRESSIONAL RECORD. MARCH 6,`): every readable header votes
  for an offset (printed page minus PDF page index) and the pages of one granule are taken to
  be consecutive. No clear winner: no page numbers (never guessed).
- `trim` cuts the text a granule shares with its neighbours (the PDF's first and last pages
  are whole printed pages): what comes before the unit's own opening (`IN THE SENATE.` /
  `THURSDAY, March 6, 1873.`) and from the next unit's opening on.
- `clean` gives paragraphs with their printed page (and page breaks inside them): running
  headers, page-number lines and signature marks (`LXXIX--255`) dropped, words broken at a
  line end rejoined, soft hyphens and control characters removed, everything else verbatim.
- `split_debates` starts a debate at each heading (a capitals line of 2-12 words, not a
  speaker); speaker turns (`Mr. SUMNER.`, `The VICE PRESIDENT.`) only start paragraphs. Text
  under no heading is cut into page-sized debates, so no word is lost.
"""
from __future__ import annotations

import re
import statistics
from collections import Counter
from dataclasses import dataclass
from datetime import date
from typing import Sequence

from crecsearch.passages import Para

__all__ = ["Trim", "clean", "is_heading", "is_speaker", "page_numbers", "page_offset",
           "split_debates", "trim"]

SOFT_HYPHEN = "­"
EDGE_LINES = 3          # running headers and page numbers are looked for in a page's first lines
SHORT_LINE = 0.8        # a line shorter than this share of the page's usual line can end a paragraph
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


def _is_running_header(line: str) -> bool:
    letters = [c for c in line if c.isalpha()]
    if not letters or len(line) > 90:
        return False
    if sum(c.islower() for c in letters) > 0.25 * len(letters):
        return False
    upper = re.sub(r"[^A-Z]", "", line.upper())
    return any(w in upper for w in _HEADER_WORDS)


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
    letters = re.sub(r"[^A-Za-z]", "", token).upper()
    return len(letters) >= 3 and any(m.startswith(letters[:3]) for m in _MONTHS)


def _header_numbers(line: str, year: int | None) -> list[tuple[int, str]]:
    """(number, side) candidates for the printed page in a running header: the first token
    (`left`, even pages) and the last (`right`, odd pages), a number after a month name (the
    date) excluded. With both present, only those on their page's side are kept, and the year
    is dropped while another remains."""
    tokens = line.split()
    found: list[tuple[int, str]] = []
    if tokens:
        n = _number(tokens[0])
        if n is not None:
            found.append((n, "left"))
    if len(tokens) > 1:
        n = _number(tokens[-1])
        if n is not None and not _month_like(tokens[-2]):
            found.append((n, "right"))
    if len(found) == 2:
        found = [(n, side) for n, side in found if (n % 2 == 0) == (side == "left")] or found
        if year is not None and len(found) == 2:
            found = [c for c in found if c[0] != year] or found
    return found


def page_offset(pages: Sequence[str], year: int | None = None) -> int | None:
    """printed page - PDF page index, by majority of the running headers' numbers; None when
    it can't be told: the winner needs two votes and no rival with two, or (alone in the unit)
    one vote on its page's side (even numbers at the left of a header, odd at the right)."""
    votes: Counter[int] = Counter()
    sided: list[bool] = []
    for i, page in enumerate(pages):
        lines = _lines(page)
        for k in _edge_lines(lines):
            line = lines[k].strip()
            if _is_running_header(line):
                for n, side in _header_numbers(line, year):
                    votes[n - i] += 1
                    sided.append((n % 2 == 0) == (side == "left"))
            else:
                m = _BARE_NUMBER.match(line)
                if m:
                    votes[int(m.group(1)) - i] += 1
                    sided.append(False)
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


def page_numbers(text: str, year: int | None = None) -> list[str | None]:
    """The printed page of each PDF page ("\\f"-separated), all None if it can't be told."""
    pages = _strip_controls(text).split("\f")
    offset = page_offset(pages, year)
    return [None if offset is None else str(i + offset) for i in range(len(pages))]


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


def _norm(line: str) -> str:
    return " ".join(re.sub(r"[^A-Z]", " ", line.upper()).split())


def _openings(pages: list[list[str]], which: Sequence[int]) -> list[Opening]:
    """Chamber openings on the given PDF pages: a line `SENATE—Tuesday, March 19, 1991`, or a
    chamber line (`IN THE SENATE.`, `HOUSE OF REPRESENTATIVES`) with a day line (`THURSDAY,
    March 6, 1873.`) as the next line carrying text; `EXTENSIONS OF REMARKS` alone."""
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


def trim(text: str, chamber: str | None, day: date) -> Trim:
    """The unit's own text: from its opening (chamber `chamber`, None for any, on `day`) found
    on the first two PDF pages, to the next unit's opening on the last two. An end not found
    keeps the rest; a start not found keeps everything before. Page count ("\\f") is kept."""
    pages = [_lines(p) for p in _strip_controls(text).split("\f")]
    n = len(pages)
    own = [o for o in _openings(pages, range(min(2, n)))
           if (chamber is None or o.chamber == chamber)
           and (o.day == day or (o.day is None and o.chamber in _DATELESS))]
    start = own[0] if own else None
    if start is not None:
        for p in range(start.page):
            pages[p] = []
        pages[start.page] = pages[start.page][start.line:]
    found_chamber = start.chamber if start is not None else None
    end = None
    # (with no start found, the first page may hold the previous unit's opening: not an end)
    for o in _openings(pages, range(max(0 if start is not None else 1, n - 2), n)):
        if start is not None and o.page == start.page and o.line == 0:
            continue  # its own opening (now line 0 of its page)
        if (o.chamber, o.day) != ((found_chamber or chamber), day):
            end = o
            break
    if end is not None:
        pages[end.page] = pages[end.page][:end.line]
        for p in range(end.page + 1, n):
            pages[p] = []
    return Trim("\f".join("\n".join(p) for p in pages), start is not None, end is not None,
                found_chamber)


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


def _drop_edges(lines: list[str], printed: str | None) -> list[str]:
    """A page's lines without its running header, page-number line, signature mark and the
    OCR debris (lines with no letter or digit) at its top and bottom."""
    keep = list(lines)
    for k in _edge_lines(keep):
        line = keep[k].strip()
        m = _BARE_NUMBER.match(line)
        if _is_running_header(line) or (m and printed is not None and m.group(1) == printed):
            keep[k] = ""
    tail = [i for i, line in enumerate(keep) if _has_alnum(line)][-2:]
    for k in tail:
        if _SIGNATURE.match(keep[k].strip()):
            keep[k] = ""
    first = next((i for i, line in enumerate(keep) if _has_alnum(line)), len(keep))
    last = max((i for i, line in enumerate(keep) if _has_alnum(line)), default=-1)
    return [line for line in keep[first:last + 1]]


_HYPHENATED = re.compile(r"[A-Za-z]+(?:-[A-Za-z]+)+")


def _hyphenated_words(pages: list[list[str]]) -> set[str]:
    """Hyphenated words printed whole on a line anywhere in the unit (lower case)."""
    out = set()
    for lines in pages:
        for line in lines:
            body = line.replace(SOFT_HYPHEN, "").rstrip()
            if body.endswith("-"):
                body = body.rsplit(None, 1)[0] if " " in body else ""
            out.update(w.lower() for w in _HYPHENATED.findall(body))
    return out


def _joint(prev: str, nxt: str, soft: bool, hyphenated: set[str]) -> tuple[str, str]:
    """(prev, joint) for joining `nxt` after `prev`: a soft-hyphen line end joins directly; a
    hyphen between letters before a lower-case letter is a broken word, joined without the
    hyphen unless the hyphenated form appears elsewhere in the unit; any other line-end hyphen
    is kept, with no space; else one space."""
    if soft:
        return prev, ""
    if prev.endswith("-") and len(prev) > 1 and prev[-2] != " ":
        if prev[-2].isalpha() and nxt[:1].islower():
            left = re.search(r"[A-Za-z-]*-$", prev).group(0)
            right = re.match(r"[A-Za-z]*", nxt).group(0)
            if (left + right).lower() not in hyphenated:  # `consti-tution`
                return prev[:-1], ""
        return prev, ""
    return prev, " "


def clean(text: str, pages: Sequence[str | None] | None = None, *,
          year: int | None = None) -> list[Para]:
    """Paragraphs of OCR text ("\\f" between PDF pages), each with its printed page (`pages`,
    default read from the running headers; None where unknown) and the page breaks inside it.
    A paragraph ends at a blank line, after a short line ending a sentence, before a speaker
    turn, and around a run of capitals lines (a heading, kept whole; a day line `TUESDAY,
    MARCH 19, 1935` ends such a run)."""
    raw_pages = _strip_controls(text).split("\f")
    if pages is None:
        pages = page_numbers(text, year)
    if len(pages) != len(raw_pages):
        raise ValueError(f"{len(pages)} page numbers for {len(raw_pages)} pages")
    page_lines = [_drop_edges(_lines(p), pages[i]) for i, p in enumerate(raw_pages)]
    hyphenated = _hyphenated_words(page_lines)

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
                last, joint = _joint(parts[-1], line, soft, hyphenated)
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
