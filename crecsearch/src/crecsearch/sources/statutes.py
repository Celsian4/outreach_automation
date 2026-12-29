"""The United States Statutes at Large (1789 on) from GovInfo's USLM XML.

GovInfo publishes every volume as one keyed USLM file in its bulk data
(https://www.govinfo.gov/bulkdata/STATUTE/{v}/STATUTE-{v}.xml, no key needed). Each statute
(act, resolution, proclamation, treaty) is its own element there, with its metadata and page
markers, so nothing is scanned or OCR'd.

A unit is one statute. Its id is GovInfo's granule id (`STATUTE-36-Pg1351-2`: the volume, the
statute's first page, and -2, -3 ... for later statutes starting on the same page), checked
against the volume's granule list when the API answers (Ruling S2). Listing a year reads the
volumes that hold statutes of that year (`VOLUME_YEARS`); a statute is filed under its own date
(approval, proclamation, signing), moved into its volume's years when it falls outside them (a
treaty signed years before it was printed; Ruling S3). Fetching a statute slices it out of its
volume, which is read once and kept in memory for the next statutes (`VOLUME_CACHE`).

The metadata is not trusted blindly (Ruling S4): the volume comes from the file, not the
citation (388 citations name another volume); a statute without a page in its citation takes
the page in force from the page markers before it, else its granule's; written-out dates
(`Jan. 19, 1976`) are parsed; a statute with no date takes the one before it.

Splitting: the text without margin notes, editors' footnotes (setting statute_footnotes),
page-marker text or running heads, one paragraph per structural block. A statute of more than
`statute_group_words` words is ranked in parts, by its divisions, titles, subtitles, parts or
chapters, so a section of an omnibus act can rank on its own (Ruling S5). Each passage carries
a context line for the embedder: the statute's label and title, its place in the statute and
its margin notes, because a bare section ("Sec. 4. That the board shall ...") says nothing
of its subject.
"""
from __future__ import annotations

import gzip
import re
import threading
import xml.etree.ElementTree as ET
from collections import OrderedDict
from dataclasses import dataclass, field
from datetime import date
from typing import TYPE_CHECKING, Iterator

from crecsearch.citations import MONTHS
from crecsearch.model import Debate, Passage, Unit
from crecsearch.passages import Para, make_passages
from crecsearch.sources import RawUnit, UnitRef, register

if TYPE_CHECKING:
    from crecsearch.config import Config
    from crecsearch.govinfo import GovInfo

NAME = "statutes"
FIRST_YEAR = 1789
PUBLIC = "https://www.govinfo.gov"
BULK = PUBLIC + "/bulkdata/STATUTE/{v}/STATUTE-{v}.xml"
NS = "{http://schemas.gpo.gov/xml/uslm}"
VOLUME_CACHE = 8  # volumes kept in memory (statutes of 1789-1845 come from 4 at once; ~70 MB each at most)

# The years each volume's statutes fall in (from the dates of its laws, 2026-12-20). Volumes 6
# (private laws), 7 (Indian treaties) and 8 (foreign treaties) cover 1789-1845. From volume 65
# (1951) on, one volume a year: v+1886, with laws signed early the next January.
VOLUME_YEARS: dict[int, tuple[int, int]] = {
    1: (1789, 1799), 2: (1800, 1813), 3: (1813, 1823), 4: (1824, 1835), 5: (1836, 1845),
    6: (1789, 1845), 7: (1789, 1845), 8: (1789, 1845), 9: (1846, 1851), 10: (1852, 1855),
    11: (1856, 1859), 12: (1860, 1863), 13: (1864, 1865), 14: (1865, 1867), 15: (1867, 1869),
    16: (1869, 1871), 17: (1871, 1873), 18: (1873, 1875), 19: (1876, 1877), 20: (1877, 1879),
    21: (1879, 1881), 22: (1881, 1883), 23: (1884, 1885), 24: (1886, 1887), 25: (1888, 1889),
    26: (1890, 1891), 27: (1892, 1893), 28: (1893, 1895), 29: (1896, 1897), 30: (1897, 1899),
    31: (1900, 1901), 32: (1901, 1903), 33: (1904, 1905), 34: (1905, 1907), 35: (1908, 1909),
    36: (1909, 1911), 37: (1911, 1913), 38: (1913, 1915), 39: (1915, 1917), 40: (1917, 1919),
    41: (1919, 1921), 42: (1921, 1923), 43: (1924, 1925), 44: (1925, 1927), 45: (1927, 1929),
    46: (1929, 1931), 47: (1931, 1933), 48: (1933, 1934), 49: (1935, 1936), 50: (1937, 1937),
    51: (1937, 1937), 52: (1938, 1938), 53: (1939, 1939), 54: (1940, 1941), 55: (1941, 1942),
    56: (1942, 1942), 57: (1943, 1943), 58: (1944, 1944), 59: (1945, 1945), 60: (1946, 1946),
    61: (1947, 1947), 62: (1948, 1948), 63: (1949, 1949), 64: (1950, 1951),
}
ANNUAL_FROM = 65


def volume_years(v: int) -> tuple[int, int]:
    if v in VOLUME_YEARS:
        return VOLUME_YEARS[v]
    if v >= ANNUAL_FROM:
        return v + 1886, v + 1887
    raise ValueError(f"no Statutes at Large volume {v}")


def volumes_for(year: int) -> list[int]:
    """The volumes holding statutes filed under `year`."""
    out = [v for v, (lo, hi) in VOLUME_YEARS.items() if lo <= year <= hi]
    for v in (year - 1887, year - 1886):
        if v >= ANNUAL_FROM:
            out.append(v)
    return out


# ---- the statute kinds (stored in the `chamber` column, filterable) ------------------------
KINDS = ("public-law", "private-law", "resolution", "proclamation", "treaty", "other")
_TREATY_WORDS = ("treaty", "treaties", "convention", "agreement", "protocol", "declaration",
                 "arrangement", "supplementary", "article")
_PROCLAMATION_WORDS = ("proclamation", "executiveorder", "executive order", "memorandum")


def kind_of(tag: str, meta: dict) -> str:
    typ = (meta.get("type") or "").lower()
    private = (meta.get("publicPrivate") or "").lower() == "private" or "private" in typ
    if tag == "pLaw":
        return "private-law" if private else "public-law"
    if tag == "resolution":
        return "private-law" if private else "resolution"
    if tag == "presidentialDoc":
        if any(w in typ for w in _PROCLAMATION_WORDS):
            return "proclamation"
        if any(w in typ for w in _TREATY_WORDS):
            return "treaty"
        return "proclamation" if not typ else "other"
    return "other"


# ---- dates -----------------------------------------------------------------------------
_MONTH = {m: i + 1 for i, m in enumerate(("jan", "feb", "mar", "apr", "may", "jun", "jul", "aug",
                                          "sep", "oct", "nov", "dec"))}
_ISO = re.compile(r"(\d{4})-(\d{2})-(\d{2})")
_WRITTEN = re.compile(r"([A-Za-z]{3,})\.?\s+(\d{1,2}),?\s+(\d{4})")


def parse_date(text: str | None) -> date | None:
    """`1789-06-01`, `June 1, 1789`, `Jan. 19, 1976`, `Sept. 3, 1950` to a date; None if not."""
    text = (text or "").strip()
    m = _ISO.search(text)
    try:
        if m:
            return date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        m = _WRITTEN.search(text)
        if m and m.group(1)[:3].lower() in _MONTH:
            return date(int(m.group(3)), _MONTH[m.group(1)[:3].lower()], int(m.group(2)))
    except ValueError:
        return None
    return None


def file_date(day: date | None, volume: int, previous: date | None) -> date:
    """The date a statute is filed under: its own, moved into its volume's years (the first day
    of the first year, the last day of the last); a statute without a date, the one before it."""
    lo, hi = volume_years(volume)
    if day is None:
        day = previous or date(lo, 1, 1)
    if day.year < lo:
        return date(lo, 1, 1)
    if day.year > hi:
        return date(hi, 12, 31)
    return day


# ---- reading a volume ----------------------------------------------------------------------
STATUTE_TAGS = {"pLaw", "resolution", "presidentialDoc", "document"}
_PAGE_ID = re.compile(r"/us/stat/[^/]*/([^/@\s]+)")
_STAT_CITE = re.compile(r"(\d+)\s*Stat\.?\s*\]?\s*([A-Z]?\d+)")
_PL = re.compile(r"(?:Public|Private)\s+Law\s+(?:No\.?\s*)?(\d+)\s*[–-]\s*(\d+)", re.I)


def _ln(tag) -> str:
    return tag.rsplit("}", 1)[-1] if isinstance(tag, str) else ""


def _meta(el) -> dict[str, str]:
    """The first value of each metadata field of a statute (`dc:` names without the prefix)."""
    out: dict[str, str] = {}
    m = el.find(NS + "meta")
    for x in (m if m is not None else ()):
        value = " ".join("".join(x.itertext()).split())
        if value:
            out.setdefault(_ln(x.tag), value)
    cites = [" ".join("".join(x.itertext()).split()) for x in (m if m is not None else ())
             if _ln(x.tag) == "citableAs"]
    out["_cites"] = "|".join(c for c in cites if c)
    return out


def _page(marker) -> str | None:
    """The page a marker begins (None for a page's bottom marker or one with no page)."""
    if marker.get("renderingPosition") == "bottom":
        return None
    m = _PAGE_ID.search(marker.get("identifier") or "")
    return m.group(1).upper() if m else None  # `a73` in some markers, `A73` in ids and citations


@dataclass
class Statute:
    granule_id: str
    xml: bytes
    tag: str
    role: str
    meta: dict
    page: str | None
    day: date
    day_text: str
    verified: bool = False
    own_day: date | None = None

    def summary(self, volume: int, package_id: str) -> dict:
        return {"granuleId": self.granule_id, "packageId": package_id, "volume": volume,
                "tag": self.tag, "role": self.role, "page": self.page,
                "date": self.day.isoformat(), "dateText": self.day_text,
                "ownDate": self.own_day.isoformat() if self.own_day else None,
                "verified": self.verified, "meta": self.meta}


def read_volume(data: bytes, volume: int, granules: list[dict] | None = None) -> list[Statute]:
    """Every statute of a volume's USLM XML in document order, with its unit id, start page and
    filing date. `granules`: the volume's granule list from the API (None when not had): ids
    found there are marked verified, and a statute whose derived id isn't there takes an unused
    one of its page if there is one."""
    if data[:2] == b"\x1f\x8b":
        data = gzip.decompress(data)
    root = ET.fromstring(data)
    package_id = f"STATUTE-{volume}"
    found: list[tuple] = []  # (element, component role, page in force before it)
    page: list[str | None] = [None]

    def walk(el, role: str) -> None:
        for child in el:
            tag = _ln(child.tag)
            if tag == "page":
                page[0] = _page(child) or page[0]
            elif tag == "component":
                walk(child, child.get("role") or "")
            elif tag in STATUTE_TAGS and child.find(NS + "meta") is not None:
                found.append((child, role, page[0]))
                for m in child.iter(NS + "page"):  # the page in force after it
                    page[0] = _page(m) or page[0]
            else:
                walk(child, role)

    walk(root, "")
    known = {str(g.get("granuleId")) for g in granules or () if g.get("granuleId")}
    titled = sorted(((_page_key(str(g["granuleId"])), str(g["granuleId"]), _norm_title(g.get("title")))
                     for g in granules or () if g.get("granuleId") and "-Pg" in str(g["granuleId"])
                     and "Matter" not in str(g["granuleId"])))
    used: set[str] = set()
    per_page: dict[str, int] = {}
    out: list[Statute] = []
    previous: date | None = None
    for el, role, before in found:
        meta = _meta(el)
        cited = next((m.group(2).upper() for m in _STAT_CITE.finditer(meta["_cites"])), None)
        first_inside = next((p for p in (_page(m) for m in el.iter(NS + "page")) if p), None)
        start = cited or before or first_inside
        if start is None and titled:  # no page anywhere: the granule of the same title, in order
            want = _norm_title(meta.get("title"))
            for key, gid_, t in titled:
                if gid_ not in used and t and want and (t.startswith(want[:40]) or want.startswith(t[:40])):
                    start = gid_.split("-Pg", 1)[1].split("-", 1)[0]
                    titled = [x for x in titled if x[0] > key]
                    break
        text_day = meta.get("approvedDate") or meta.get("date") or ""
        own = parse_date(text_day)
        if own is None:
            sub = el.find(f".//{NS}approvedDate")
            own = parse_date(sub.get("date") if sub is not None else None)
        day = file_date(own, volume, previous)
        previous = day
        base = f"{package_id}-Pg{start}" if start else f"{package_id}-Pg0"
        per_page[base] = per_page.get(base, 0) + 1
        gid = base if per_page[base] == 1 else f"{base}-{per_page[base]}"
        verified = gid in known
        if known and not verified:
            spare = sorted(k for k in known - used if re.fullmatch(re.escape(base) + r"(-\d+)?", k))
            if spare:
                gid, verified = spare[0], True
        n = 2
        while gid in used:  # never two units with one id
            gid = f"{base}-x{n}"
            n += 1
        used.add(gid)
        tail, el.tail = el.tail, None  # text after the closing tag isn't the statute's
        body = ET.tostring(el, encoding="utf-8")
        el.tail = tail
        out.append(Statute(gid, body, _ln(el.tag), role, meta,
                           start, day, text_day, verified, own))
    return out


def _page_key(granule_id: str) -> tuple:
    m = re.search(r"-Pg([A-Z]*)(\d+)(?:-(\d+))?$", granule_id)
    return (m.group(1), int(m.group(2)), int(m.group(3) or 1)) if m else ("~", 0, 0)


def _norm_title(title) -> str:
    """A title for matching: no `Public Law 112-1:` prefix, no `An act` / `Joint resolution`,
    letters only, lower case."""
    t = re.sub(r"^\s*[^:]{0,40}?\b(?:Law|Res\.?|Resolution|Chap\.?)[^:]{0,20}:\s*", "", str(title or ""))
    t = re.sub(r"^\s*(?:an act|a joint resolution|joint resolution|an act)\s+", "", t, flags=re.I)
    return re.sub(r"[^a-z]", "", t.lower())


# ---- text ------------------------------------------------------------------------------------
SKIP = {"meta", "footnote", "centerRunningHead", "leftRunningHead", "rightRunningHead", "img",
        "sidenote", "page"}
BLOCKS = {"p", "section", "subsection", "paragraph", "subparagraph", "clause", "subclause",
          "item", "subitem", "level", "longTitle", "enactingFormula", "resolvingClause",
          "preamble", "recital", "tr", "listItem", "signatures", "signature", "action", "note",
          "preface", "coverText", "division", "subdivision", "title",
          "subtitle", "part", "subpart", "chapter", "subchapter", "article", "block",
          "proviso", "quotedContent", "attestation"}
QUOTED = {"quotedContent", "quotedText"}
GROUPS = ("division", "subdivision", "title", "subtitle", "part", "subpart", "chapter",
          "subchapter", "article")
_SOFT = re.compile("[\u00ad\u200b]")
_WS = re.compile(r"\s+")


@dataclass
class _Block:
    text: str = ""
    page: str | None = None
    breaks: list = field(default_factory=list)
    path: tuple = ()  # ((tag, label), ...) of the structural parts it is in
    section: tuple | None = None  # (value, label) of the section it is in
    notes: list = field(default_factory=list)  # its margin notes


def _plain(el) -> str:
    """An element's words without margin notes, footnotes or page-marker text."""
    out: list[str] = []

    def w(x) -> None:
        if _ln(x.tag) in SKIP or (_ln(x.tag) == "ref" and "footnoteRef" in (x.get("class") or "")):
            if x.tail:
                out.append(x.tail)
            return
        if x.text:
            out.append(x.text)
        for c in x:
            w(c)
        if x.tail:
            out.append(x.tail)

    if el.text:
        out.append(el.text)
    for c in el:
        w(c)
    return " ".join(_SOFT.sub("", "".join(out)).split())


def _label(el) -> tuple[str, str]:
    """(value, label) of a part or section: its number's value and its number and heading."""
    num, head = el.find(NS + "num"), el.find(NS + "heading")
    value = (num.get("value") or "").strip() if num is not None else ""
    text = " ".join(x for x in (_plain(num) if num is not None else "",
                                _plain(head) if head is not None else "") if x)
    if not value and num is not None:
        m = re.search(r"([0-9]+[A-Za-z]?|[IVXLC]+|[A-Z]{1,3})\b", _plain(num).replace("SEC", ""))
        value = m.group(1) if m else ""
    return value, text.strip(" .—-")


def statute_blocks(xml: bytes, first_page: str | None, footnotes: bool = False) -> list[_Block]:
    """A statute's text as paragraphs, each with the page it starts on, the later pages that
    begin inside it, its place in the statute and its margin notes."""
    root = ET.fromstring(xml)
    blocks: list[_Block] = []
    cur = [_Block(page=first_page)]
    page = [first_page]
    quoted = [0]

    def flush(path, section) -> None:
        b = cur[0]
        text = " ".join(_SOFT.sub("", b.text).split())
        if text:
            b.text = text
            b.path, b.section = path, section
            blocks.append(b)
            cur[0] = _Block(page=page[0])
        else:  # nothing yet: its margin notes go with the next words
            cur[0] = _Block(page=page[0], notes=b.notes)

    def add(text: str) -> None:
        if not text:
            return
        b = cur[0]
        if not b.text.strip():
            b.page = page[0]
        b.text += text

    def walk(el, path: tuple, section) -> None:
        for child in el:
            tag = _ln(child.tag)
            if tag == "page":
                p = _page(child)
                if p:
                    page[0] = p
                    b = cur[0]
                    if b.text.strip():
                        b.breaks.append((len(" ".join(_SOFT.sub("", b.text).split())) + 1, p))
                    else:
                        b.page = p
                add(child.tail or "")
                continue
            if tag == "sidenote":
                note = _plain(child)
                if note:
                    cur[0].notes.append(note)
                add(child.tail or "")
                continue
            if tag == "footnote":
                if footnotes:
                    flush(path, section)
                    add(_plain(child))
                    flush(path, section)
                add(child.tail or "")
                continue
            if tag in SKIP or (tag == "ref" and "footnoteRef" in (child.get("class") or "")):
                add(child.tail or "")
                continue
            block = tag in BLOCKS
            sub_path, sub_section = path, section
            if quoted[0] == 0:  # the parts of a law quoted to amend it are not this statute's
                if tag in GROUPS:
                    sub_path = path + ((tag, _label(child)),)
                elif tag == "section":
                    sub_section = _label(child)
            if tag in QUOTED:
                quoted[0] += 1
            if block:
                flush(path, section)
            add(child.text or "")
            walk(child, sub_path, sub_section)
            if tag in QUOTED:
                quoted[0] -= 1
            if block:
                flush(sub_path, sub_section)
            add(child.tail or "")

    add(root.text or "")
    walk(root, (), None)
    flush((), None)
    # a page break offset was counted on the raw text; recount on the cleaned text
    for b in blocks:
        b.breaks = [(min(off, max(0, len(b.text) - 1)), p) for off, p in b.breaks if off < len(b.text)]
        if b.page is None:
            b.page = first_page
    return blocks


# ---- citations -----------------------------------------------------------------------------
def _day_words(d: date) -> str:
    return f"{MONTHS[d.month - 1]} {d.day}, {d.year}"


def _pages(start: str | None, first: str, last: str) -> str:
    pin = first if last == first else f"{first}-{last}"
    return pin if pin == start else f"{start}, {pin}" if start else pin


def _parts(path: tuple, section) -> str:
    bits = []
    for tag, (value, _) in path:
        if tag == "division" and value:
            bits.append(f"div. {value}")
        elif tag == "title" and value:
            bits.append(f"tit. {value}")
    if section and section[0]:
        bits.append(f"\u00a7 {section[0]}")
    return "".join(f", {b}" for b in bits)


def statute_label(s: dict) -> str:
    """How the statute is named in a citation, without pages: `Pub. L. No. 94-553`,
    `Act of June 25, 1910, ch. 386`, `H. Con. Res. 150`, `Proclamation No. 2859`."""
    meta, kind = s["meta"], s["kind"]
    day = _own_day(s)
    title = meta.get("title", "")
    pl = _PL.search(meta.get("_cites", "") + " " + title)
    number = meta.get("docNumber", "").rstrip(".—- ")
    typ = meta.get("type", "")
    if kind in ("public-law", "private-law") and s["tag"] == "pLaw":
        if pl and day.year >= 1957:
            return f"{'Priv' if kind == 'private-law' else 'Pub'}. L. No. {pl.group(1)}-{pl.group(2)}"
        if typ.lower().startswith("chap") and number:
            return f"Act of {_day_words(day)}, ch. {number}"
        if pl:
            return f"{'Priv' if kind == 'private-law' else 'Pub'}. L. No. {pl.group(1)}-{pl.group(2)}"
        return f"Act of {_day_words(day)}" + (f", ch. {number}" if number else "")
    if kind == "proclamation":
        return f"Proclamation No. {number}" if number.isdigit() else f"Proclamation of {_day_words(day)}"
    prefix = re.match(r"\s*([^:]{2,40}?):", title)
    if kind in ("resolution", "private-law") and prefix:
        return prefix.group(1).strip()
    if kind == "treaty":
        return f"{typ or 'Treaty'} of {_day_words(day)}"
    if typ and number:
        return f"{typ} {number}"
    return title[:80] or f"Statute of {_day_words(day)}"


def _own_day(s: dict) -> date:
    """The statute's own date (a treaty's signing, a law's approval) for its citation; the
    filing date when it has none."""
    return date.fromisoformat(s.get("ownDate") or s["date"])


def cite(s: dict, volume: int, path: tuple, section, first: str, last: str) -> str:
    label = statute_label(s)
    pages = _pages(s.get("page"), first, last)
    year = _own_day(s).year
    tail = "" if label.startswith(("Act of", "Proclamation of")) or " of " in label else f" ({year})"
    return f"{label}{_parts(path, section)}, {volume} Stat. {pages}{tail}"


# ---- the source ------------------------------------------------------------------------------
class StatutesSource:
    """The Statutes at Large, 1789 on, from GovInfo's USLM volumes."""

    def __init__(self, name: str = NAME):
        self.name = name
        self.years = (FIRST_YEAR, None)
        self.edition = "bound"
        # search lists this source's results apart from the Record's, with its own kinds
        self.group = "Statutes at Large"
        self.chambers = KINDS
        self.hidden_chambers = ("private-law",)  # shown with `search --private`
        # how the source describes itself to people searching (crecsearch.groups.source_info)
        self.label = "Statutes at Large"
        self.about = "Every law and resolution of Congress as officially printed, from 1789 on."
        self.text_from = "GovInfo's digital text. Not a scan."
        self.cite = "Act of June 25, 1910, ch. 386, 36 Stat. 814"
        self.chamber_labels = {"public-law": "Public laws", "private-law": "Private laws",
                               "resolution": "Resolutions", "proclamation": "Proclamations",
                               "treaty": "Treaties", "other": "Other"}
        self._volumes: OrderedDict[int, dict[str, Statute]] = OrderedDict()
        self._lock = threading.Lock()
        self._loading: dict[int, threading.Lock] = {}

    # ---- network (through GovInfo) ------------------------------------------------------
    def _granules(self, client: "GovInfo", volume: int) -> list[dict] | None:
        """The volume's API granule list; None when the API can't give it (ids then derived)."""
        try:
            return list(client.granules(f"STATUTE-{volume}"))
        except Exception as exc:  # noqa: BLE001 - a missing list only loses the id check
            if getattr(exc, "transient", False):
                raise
            return None

    def volume(self, client: "GovInfo", volume: int) -> dict[str, Statute]:
        """The volume's statutes by unit id, read once and cached (one download at a time per
        volume, however many fetch threads ask)."""
        with self._lock:
            if volume in self._volumes:
                self._volumes.move_to_end(volume)
                return self._volumes[volume]
            gate = self._loading.setdefault(volume, threading.Lock())
        with gate:
            with self._lock:
                if volume in self._volumes:
                    return self._volumes[volume]
            data = client.content(BULK.format(v=volume))
            statutes = read_volume(data, volume, self._granules(client, volume))
            by_id = {s.granule_id: s for s in statutes}
            with self._lock:
                self._volumes[volume] = by_id
                while len(self._volumes) > VOLUME_CACHE:
                    self._volumes.popitem(last=False)
            return by_id

    def list_units(self, client: "GovInfo", start: date, end: date) -> Iterator[UnitRef]:
        vols = sorted({v for y in range(start.year, end.year + 1) for v in volumes_for(y)})
        for v in vols:
            try:
                statutes = self.volume(client, v)
            except Exception as exc:  # a future volume not published yet
                if getattr(exc, "status", None) == 404 and v >= ANNUAL_FROM:
                    continue
                raise
            for s in statutes.values():
                if start <= s.day <= end:
                    yield UnitRef(self.name, f"STATUTE-{v}", s.granule_id)

    def fetch(self, client: "GovInfo", ref: UnitRef) -> RawUnit:
        volume = _volume_of(ref.package_id)
        s = self.volume(client, volume).get(ref.granule_id)
        if s is None:
            raise ValueError(f"{ref.granule_id}: not in volume {volume} as GovInfo now has it")
        return RawUnit(ref, s.summary(volume, ref.package_id), s.xml)

    # ---- parsing and splitting (no network) -------------------------------------------------
    def parse(self, raw: RawUnit) -> Unit:
        s = raw.summary
        gid, package_id = raw.ref.granule_id, raw.ref.package_id
        if s.get("granuleId") != gid or s.get("packageId") != package_id:
            raise ValueError(f"summary is for {s.get('granuleId')!r}, not {gid!r}")
        volume = int(s["volume"])
        meta = s["meta"]
        day = date.fromisoformat(s["date"])
        kind = kind_of(s["tag"], meta)
        congress = _int(meta.get("congress")) or _congress_of(day)
        title = meta.get("title") or _title_of(raw.html) or "Untitled"
        page = s.get("page") or "0"
        return Unit(source=self.name, unit_id=gid, package_id=package_id, date=day,
                    congress=congress, session=_int(meta.get("session")) or 0, chamber=kind,
                    edition="bound", volume=volume, title=title,
                    pdf_url=(f"{PUBLIC}/content/pkg/{package_id}/pdf/{gid}.pdf" if s.get("verified")
                             else f"{PUBLIC}/content/pkg/{package_id}/pdf/{package_id}.pdf"),
                    details_url=(f"{PUBLIC}/app/details/{package_id}/{gid}" if s.get("verified")
                                 else f"{PUBLIC}/app/details/{package_id}"),
                    scanned=False, pages=(page, page))

    def split(self, unit: Unit, raw: RawUnit, cfg: "Config") -> list[tuple[Debate, list[Passage]]]:
        s = {**raw.summary, "kind": unit.chamber}
        skip = {x.strip() for x in cfg.get("statute_skip_parts").split(",") if x.strip()}
        if s.get("role") in skip:
            return []
        blocks = statute_blocks(raw.html, s.get("page"), footnotes=cfg.int("statute_footnotes") == 1)
        if not blocks:
            return []
        label = statute_label(s)
        groups = _group(blocks, cfg.int("statute_group_words"))
        out = []
        for gi, (gpath, gblocks) in enumerate(groups):
            debate_id = unit.unit_id if len(groups) == 1 else f"{unit.unit_id}-g{gi}"
            heading = unit.title if not gpath else f"{_short(_bare_title(unit.title), 12)} \u2014 " + "; ".join(
                lbl for _, (_, lbl) in gpath if lbl)
            debate = Debate(source=unit.source, debate_id=debate_id, unit_id=unit.unit_id,
                            heading=heading, date=unit.date, chamber=unit.chamber, ordinal=gi)
            paras = [Para(b.text, b.page or unit.pages[0], tuple(b.breaks)) for b in gblocks]
            cuts = make_passages(paras, cfg)
            passages = []
            pos = 0
            for i, (text, first, last) in enumerate(cuts):
                b = _first_block(gblocks, text, pos)
                pos = gblocks.index(b)
                notes = [n for blk in _blocks_in(gblocks, pos, text) for n in blk.notes]
                where = "; ".join(lbl for _, (_, lbl) in b.path if lbl)
                sec = b.section[1] if b.section else ""
                context = " ".join(x for x in (
                    f"{label} ({unit.date.year}): {_short(_bare_title(unit.title), 40).rstrip('.')}.",
                    f"{where}." if where else "", f"{sec}." if sec else "",
                    f"Margin notes: {'; '.join(notes)}." if notes else "") if x)
                passages.append(Passage(
                    source=unit.source, passage_id=f"{debate_id}-p{i}", debate_id=debate_id,
                    ordinal=i, text=text, page_start=first, page_end=last,
                    citation=cite(s, unit.volume, b.path, b.section, first, last),
                    pdf_url=unit.pdf_url, scanned=False, context=_short(context, 120)))
            out.append((debate, passages))
        return out


def _first_block(blocks: list[_Block], text: str, start: int) -> _Block:
    """The block a passage starts in (passages come in order; blocks are joined by blank lines)."""
    head = text.split("\n\n", 1)[0][:60]
    for b in blocks[start:]:
        if head and head in b.text:
            return b
    return blocks[start]


def _blocks_in(blocks: list[_Block], start: int, text: str) -> list[_Block]:
    n = text.count("\n\n") + 1
    return blocks[start:start + n]


def _group(blocks: list[_Block], limit: int) -> list[tuple[tuple, list[_Block]]]:
    """A long statute's parts to rank separately: split by the outermost structural part while
    a part is over `limit` words; blocks outside any part at that level stay with their run."""
    def words(bs):
        return sum(len(b.text.split()) for b in bs)

    def split(bs: list[_Block], depth: int, path: tuple) -> list[tuple[tuple, list[_Block]]]:
        if words(bs) <= limit or not any(len(b.path) > depth for b in bs):
            return [(path, bs)]
        runs: list[tuple[object, list[_Block]]] = []
        for b in bs:
            key = b.path[depth] if len(b.path) > depth else None
            if runs and runs[-1][0] == key:
                runs[-1][1].append(b)
            else:
                runs.append((key, [b]))
        out = []
        for key, run in runs:
            out.extend(split(run, depth + 1, path + (key,)) if key is not None else [(path, run)])
        return out

    return split(blocks, 0, ()) if limit > 0 else [((), blocks)]


def _bare_title(title: str) -> str:
    """A title without its `Chap. 386:` / `Public Law 94-553:` / `H. Con. Res. 5:` prefix."""
    m = re.match(r"\s*(?:Chap(?:ter|\.)?|Public Law|Private Law|Public Resolution|[HS]\.\s?(?:J\.\s?|Con\.\s?)?Res\.)[^:]{0,30}:\s*", title, re.I)
    return title[m.end():] if m else title


def _short(text: str, words: int) -> str:
    parts = text.split()
    return text if len(parts) <= words else " ".join(parts[:words]) + " ..."


def _title_of(xml: bytes) -> str:
    try:
        root = ET.fromstring(xml)
    except ET.ParseError:
        return ""
    for tag in ("officialTitle", "docTitle", "heading"):
        el = root.find(f".//{NS}{tag}")
        if el is not None and _plain(el):
            return _plain(el)
    return ""


def _int(value) -> int | None:
    try:
        return int(str(value).strip())
    except (TypeError, ValueError):
        return None


def _congress_of(day: date) -> int:
    return max(1, (day.year - 1789) // 2 + 1)


def _volume_of(package_id: str) -> int:
    m = re.fullmatch(r"STATUTE-(\d+)", package_id or "")
    if not m:
        raise ValueError(f"not a Statutes at Large package id: {package_id!r}")
    return int(m.group(1))


STATUTES = StatutesSource()
register(STATUTES)
