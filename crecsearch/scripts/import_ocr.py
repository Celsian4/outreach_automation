"""Import the AI OCR trial's page JSON (scripts/ocr_pdfs.py) into a test index home.

    python crecsearch/scripts/import_ocr.py OUT HOME [--engine paddle dots pdftext]
        [--pdfs DIR] [--resume] [--readers 32] [--no-garbled]
        [--units-per-hour 1.71] [--globe-pages 115000]

OUT is ocr_pdfs.py's output folder (OUT/<pdf name>/<engine>/p0001.json); HOME a separate index
home, such as ~/CRECSearch-ocrtest (never your main one). Each PDF becomes one unit of source
globe-<engine> at stage downloaded, its raw files written as the Globe source reads them: the
header blocks are each page's head, the other blocks (footers left out) its text. The session
and the Appendix come from the file name (congress-33-session-1-part-1, ...-appendix, ...); a
name it can't read is refused and listed, never guessed. A page that failed on Colab is kept as
an empty leaf, so leaf n is always PDF page n + 1. Each leaf keeps every block's box and where its
text sits in the unit's text (for highlighting on the scan later). Long rows of dashes or dots
(leaders in tables, which the model sometimes repeats by the thousand) are cut to " ... ".
Running it again rewrites the same units; with --resume, only PDFs not imported yet.

A PDF put together from the Internet Archive's scans (scripts/globe_from_scans.py) has a
<name>.sources.json beside it in --pdfs naming each page's scan; its passages link there.

--pdfs DIR checks each PDF's page count first: a PDF with pages missing from OUT (or no output at
all) is not imported and is listed, exit code 1 (--allow-missing imports it with empty pages).
Pages are read --readers at a time, which matters when OUT is on Google Drive.

Prints, per file and engine, the pages, the pages that got a printed page number and a session,
the share of words that look garbled, seconds a page, and what OCR'ing the whole Globe would
take at that speed (Colab pay-as-you-go: units an hour x $0.10). Then look at it with
`crecsearch inspect --home HOME --pdfs <folder of the PDFs>`.
"""
from __future__ import annotations

import argparse
import html
import json
import re
import sys
import time
from concurrent.futures import ThreadPoolExecutor
from datetime import date, datetime
from pathlib import Path

from crecsearch import indexer
from crecsearch.index import DB_NAME
from crecsearch.progress import Progress
from crecsearch.sources import RawUnit, UnitRef, get
from crecsearch.sessions import special_session
from crecsearch.sources.globe import session_span


class _Bar:
    """tqdm when it is installed, else a plain line every few seconds (stderr)."""

    def __init__(self, total: int, desc: str, initial: int = 0, enabled: bool = True):
        self.total, self.desc, self.n, self.enabled = total, desc, initial, enabled
        self._tq, self._last = None, 0.0
        if not enabled:
            return
        try:
            from tqdm import tqdm
            self._tq = tqdm(total=total, initial=initial, desc=desc, unit="page", dynamic_ncols=True)
        except ImportError:
            pass

    def update(self, k: int = 1) -> None:
        self.n += k
        if self._tq is not None:
            self._tq.update(k)
        elif self.enabled and (time.time() - self._last > 3 or self.n >= self.total):
            self._last = time.time()
            print(f"{self.desc}: {self.n}/{self.total} pages", file=sys.stderr, flush=True)

    def write(self, text: str) -> None:
        if self._tq is not None:
            self._tq.write(text)
        else:
            print(text, flush=True)

    def close(self) -> None:
        if self._tq is not None:
            self._tq.close()


PDF_URL = "https://www.congress.gov/congressional-globe/{stem}.pdf"
UNIT_DOLLARS = 0.10
GLOBE_PAGES = 115_000
READERS = 32  # page files read at once (Google Drive answers slowly, but many at a time)
L4_UNITS_PER_HOUR = 4.82  # Colab units an hour for an L4 (mccormickml.com, 2024); pass --units-per-hour for another

_NAME = re.compile(r"congress-(\d{1,2})-(?:session-(\d)|(?:senate-?)?special-?session-?(\d)?)"
                   r"(?:-debates|-(appendix))?(?:-part-(\d{1,2}))?(?:-(appendix))?", re.IGNORECASE)
_LEADER = re.compile(r"[ \t]*(?:[-–—.·…_][ \t\n]*){6,}")
_SUPPLEMENT = re.compile(r"\bSUPPLEMENT\s+TO\b")
_DAY_LINE = re.compile(r"\b(?:MON|TUES|WEDNES|THURS|FRI|SATUR)DAY,\s+([A-Z]{3})[A-Z]*\.?\s+(\d{1,2}),\s+(18\d\d)",
                       re.IGNORECASE)
_LEAD = re.compile(r"^\[?(\d{1,4})[.,;:\]]*\s+(\S.*)$")
_TRAIL = re.compile(r"^(.*\S)\s+(\[?\d{1,4}[.,;:\]]*)$")
_MONTH = re.compile(r"\b(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\.?,?$", re.IGNORECASE)
_ENDS = ".!?:;\"'”’)]"
_TAG = re.compile(r"<[^>]+>")
BODY = ("title", "text", "footnote", "table", "other")


def parse_name(stem: str) -> tuple[int, int, int | None, bool] | None:
    """(congress, session (0: a Senate special session), part, appendix) from a PDF's name, such
    as congress-33-session-1-part-1 or congress-35-SenateSpecialSession2."""
    m = _NAME.fullmatch(stem)
    if not m or (m.group(4) and m.group(6)):
        return None
    congress, session = int(m.group(1)), int(m.group(2) or 0)
    if not (session_span(congress, session) if m.group(2) else session_days(stem)):
        return None
    return congress, session, int(m.group(5)) if m.group(5) else None, bool(m.group(4) or m.group(6))


def session_days(stem: str) -> tuple[date, date] | None:
    """The days of the special session a PDF's name gives; None for a regular session."""
    m = _NAME.fullmatch(stem)
    if not m or m.group(2):
        return None
    return special_session(int(m.group(1)), int(m.group(3) or 1))


def _head_lines(text: str) -> list[str]:
    out = []
    for line in (x.strip() for x in text.split("\n")):
        if not line:
            continue
        m = _LEAD.match(line)
        if m:
            out.append(m.group(1))
            line = m.group(2)
        m = _TRAIL.match(line)
        if m and not _MONTH.search(m.group(1)):
            out += [m.group(1), m.group(2)]
        else:
            out.append(line)
    return out


def page_layout(page: dict) -> tuple[list[str], str, list[dict]]:
    """(head lines, body text, boxes) of one page's JSON: header blocks are the head; the other
    blocks in reading order are the text, a blank line between blocks unless one ends
    mid-sentence and the next starts in lower case (a paragraph running on into the next
    column). Every block keeps its box (page-image pixels), label, Paddle merge group and
    `span`, where its text sits in the body ([start, end), None for head, footer and empty
    blocks), so a passage can later be shown as a highlight on the scan."""
    head, body, boxes = [], "", []
    for b in page.get("blocks") or []:
        text = str(b.get("text") or "").strip()
        box = {"label": b.get("label"), "bbox": b.get("bbox"), "span": None}
        if b.get("group") is not None:
            box["group"] = b["group"]
        boxes.append(box)
        if not text:
            continue
        if b.get("label") == "header":
            head += _head_lines(text)
        elif b.get("label") in BODY:
            if b.get("label") == "table":
                text = html.unescape(_TAG.sub(" ", text)).strip()
            text = _LEADER.sub(lambda m: " ... " if "\n" not in m.group(0) else " ...\n", text).strip()
            if not text or text == "...":
                continue
            if body:
                runs_on = body[-1] not in _ENDS and text[:1].islower()
                body += "\n" if runs_on else "\n\n"
            box["span"] = [len(body), len(body) + len(text)]
            body += text
    return head, body, boxes


def page_record(page: dict) -> tuple[list[str], str]:
    """(head lines, body text): page_layout without the boxes."""
    head, body, _ = page_layout(page)
    return head, body


def _garbled_share(texts: list[str]) -> float | None:
    try:
        from crecsearch.viewer.server import load_words
        from crecsearch.viewer.trace import _TOKEN, WordCheck
    except ImportError:
        return None
    check = WordCheck(load_words(None))
    words = bad = 0
    for text in texts:
        for m in _TOKEN.finditer(text):
            if any(c.isalpha() for c in m.group(0)):
                words += 1
                bad += check.suspicious(m.group(0))
    return round(bad / words, 4) if words else None


def pdf_pages(folder: Path) -> dict[str, int]:
    """{PDF name without .pdf: its page count} for the PDFs in `folder`."""
    import pypdfium2

    out = {}
    for f in sorted(Path(folder).expanduser().glob("*.pdf")):
        pdf = pypdfium2.PdfDocument(str(f))
        out[f.stem] = len(pdf)
        pdf.close()
    return out


SOURCES = ".sources.json"  # beside a PDF put together from other scans
_SCAN = re.compile(r"https://archive\.org/details/[A-Za-z0-9_.-]+/page/n\d+")


def page_links(pdfs: Path | None, stem: str, last: int) -> list[str]:
    """Each page's own scan, from <pdf name>.sources.json ({"pages": [https://archive.org/details/
    ITEM/page/nN, ...]}); [] for a PDF without one (Congress.gov's own)."""
    path = Path(pdfs).expanduser() / f"{stem}{SOURCES}" if pdfs else None
    if path is None or not path.is_file():
        return []
    links = json.loads(path.read_text())["pages"]
    if len(links) != last:
        raise SystemExit(f"{path.name} names {len(links)} pages; the PDF has {last}")
    if bad := [x for x in links if not _SCAN.fullmatch(str(x))]:
        raise SystemExit(f"{path.name}: {bad[0]!r} is not a page of an Internet Archive scan")
    return links


def _page_files(folder: Path) -> dict[int, Path]:
    found = ((re.fullmatch(r"p(\d{4,})\.json", f.name), f) for f in folder.iterdir())
    return {int(m.group(1)): f for m, f in found if m}


def _read_page(path: Path) -> dict | None:
    """A page's JSON; None if it is empty or damaged (it then counts as missing)."""
    try:
        page = json.loads(path.read_text())
    except ValueError:
        return None
    return page if isinstance(page, dict) else None


def _supplement_day(texts: list[str], span: tuple[date, date]) -> date | None:
    """The first full day line within the session: the supplement's heads print no date."""
    for text in texts:
        for m in _DAY_LINE.finditer(text):
            try:
                day = datetime.strptime(" ".join(m.groups()), "%b %d %Y").date()
            except ValueError:
                continue
            if span[0] <= day <= span[1]:
                return day
    return None


def build_unit(stem: str, engine: str, pages: dict[int, dict], last: int,
               links: list[str] | None = None) -> RawUnit:
    """One PDF's pages (1 to `last`; those not in `pages` stay empty) as a Globe unit. `links`
    (page_links): where each page's scan is, when it isn't Congress.gov's PDF."""
    congress, session, part, appendix = parse_name(stem)
    days = session_days(stem)
    info, texts = [], []
    offset = 0  # spans are in the unit's whole text ("\f" joined)
    for n in range(1, last + 1):
        page = pages.get(n, {})
        head, body, boxes = page_layout(page)
        for box in boxes:
            if box["span"]:
                box["span"] = [box["span"][0] + offset, box["span"][1] + offset]
        info.append({"leaf": n - 1, "ia": "", "head": head, "columns": 0, "boxes": boxes,
                     "size": [page.get("width"), page.get("height")],
                     "words": len(body.split()), "dropped": 0,
                     "ocr": n in pages, "truncated": bool(page.get("truncated")),
                     **({"link": links[n - 1]} if links else {})})
        texts.append(body)
        offset += len(body) + 1
    supplement = sum(bool(_SUPPLEMENT.search(" ".join(p["head"]))) for p in info) >= max(3, last / 5)
    span = days or session_span(congress, session)
    start = (_supplement_day(texts, span) if supplement else None) or span[0]
    name = (f"Congressional Globe, {congress}th Congress, "
            + (f"session {session}" if session else "special session")
            + (", debates" if "-debates" in stem else "") + (f", part {part}" if part else "") + (", Appendix" if appendix else "")
            + (", Supplement" if supplement else ""))
    summary = {"identifier": stem, "title": name, "date": start.isoformat(),
               "year": str(start.year), "volume": "", "pages": info,
               "session": [congress, session], "appendix": appendix, "supplement": supplement,
               "pdf_url": links[0].split("/page/")[0] if links else PDF_URL.format(stem=stem),
               "engine": engine,
               "model": next(iter(pages.values()), {}).get("model", "")}
    if days:
        summary["session_days"] = [d.isoformat() for d in days]
    return RawUnit(UnitRef(f"globe-{engine}", stem, stem), summary, "\f".join(texts).encode("utf-8"))


def import_engine(out: Path, engine: str, home: Path, *, progress: bool = False,
                  expected: dict[str, int] | None = None, allow_missing: bool = False,
                  resume: bool = False, readers: int = READERS, garbled: bool = True,
                  missing: dict[str, str] | None = None, pdfs: Path | None = None
                  ) -> tuple[list[dict], list[str]]:
    """Write each PDF's pages for `engine` as a unit of globe-<engine> in `home`; returns
    (one summary row per file, the file names refused). Each unit is recorded as soon as it is
    written, so an interrupted import goes on with `resume`. `expected` (pdf_pages): PDFs whose
    pages aren't all there are put in `missing` ({name: what is missing}) and, unless
    `allow_missing`, not imported. `pdfs`: the PDFs' folder, for the .sources.json of page_links."""
    out, home = Path(out).expanduser(), Path(home).expanduser()
    missing = {} if missing is None else missing
    source = f"globe-{engine}"
    src = get(source)
    rows, refused, work = [], [], []
    home.mkdir(parents=True, exist_ok=True)
    folders = {p.name for p in out.iterdir() if (p / engine).is_dir()}
    with Progress(home / indexer.PROGRESS_NAME) as prog, ThreadPoolExecutor(max(1, readers)) as pool:
        for stem in sorted(folders | set(expected or {})):
            if parse_name(stem) is None:
                refused.append(stem)
                continue
            if resume and (prog.stage_of(source, stem) or ("",))[0] in ("downloaded", "indexed"):
                continue
            files = _page_files(out / stem / engine) if stem in folders else {}
            if files or expected:
                work.append((stem, files))
        bar = _Bar(sum(len(f) for _, f in work), f"{engine} import", enabled=progress)
        for stem, files in work:
            pages = {}
            for n, page in zip(files, pool.map(_read_page, files.values())):
                bar.update()
                if page is not None:
                    pages[n] = page
            want = (expected or {}).get(stem)
            last = max(want or 0, *files, *pages, 0) if files else want or 0
            if want is not None or len(pages) < len(files):
                gone = [n for n in range(1, last + 1) if n not in pages]
                if gone:
                    missing[stem] = f"{len(gone)} of {last} pages ({_short(gone)})"
                    if want is not None and not allow_missing:
                        continue
            if not pages:
                continue
            raw = build_unit(stem, engine, pages, last, page_links(pdfs, stem, last))
            indexer._write_raw(home, raw)
            year = int(raw.summary["year"])
            prog.add_listed(source, date(year, 1, 1), date(year, 12, 31), [(stem, stem, year)])
            prog.retry([(source, stem, "downloaded")])
            info = raw.summary["pages"]
            try:
                kept = [x["kind"] for x in src._pages(raw, front=True) if info[x["leaf"]]["ocr"]]
            except ValueError:
                kept = []
            secs = [float(p.get("seconds") or 0) for p in pages.values()]
            rows.append({"file": stem, "engine": engine, "pages": last, "ocr_pages": len(pages),
                         "numbered_pages": kept.count(None), "index_pages": kept.count("index"),
                         "unnumbered_pages": kept.count("unnumbered"),
                         "truncated": sum(i["truncated"] for i in info),
                         "garbled_share": (_garbled_share(raw.html.decode().split("\f"))
                                           if garbled else None),
                         "seconds_per_page": round(sum(secs) / len(secs), 2)})
        bar.close()
    return rows, refused


def _short(numbers: list[int], show: int = 8) -> str:
    return ", ".join(map(str, numbers[:show])) + (", ..." if len(numbers) > show else "")


def estimate(rows: list[dict], *, units_per_hour: float = L4_UNITS_PER_HOUR,
             pages: int = GLOBE_PAGES) -> dict:
    """Hours and dollars to OCR `pages` at the rows' average seconds a page."""
    done = sum(r["ocr_pages"] for r in rows)
    per_page = sum(r["seconds_per_page"] * r["ocr_pages"] for r in rows) / done if done else 0.0
    hours = per_page * pages / 3600
    return {"seconds_per_page": round(per_page, 2), "hours": round(hours, 1),
            "dollars": round(hours * units_per_hour * UNIT_DOLLARS, 2)}


def main(argv=None) -> int:
    p = argparse.ArgumentParser(description=__doc__.split("\n")[0])
    p.add_argument("out", type=Path, help="ocr_pdfs.py's output folder")
    p.add_argument("home", type=Path, help="a test index home (not your main one)")
    p.add_argument("--engine", nargs="+", default=["paddle", "dots", "pdftext"])
    p.add_argument("--units-per-hour", type=float, default=L4_UNITS_PER_HOUR,
                   help=f"Colab compute units an hour of the GPU used (default {L4_UNITS_PER_HOUR}, an L4)")
    p.add_argument("--globe-pages", type=int, default=GLOBE_PAGES)
    p.add_argument("--pdfs", type=Path, help="the PDFs' folder: refuse a PDF with pages missing")
    p.add_argument("--allow-missing", action="store_true", help="import it anyway, with empty pages")
    p.add_argument("--resume", action="store_true", help="skip the PDFs already imported")
    p.add_argument("--readers", type=int, default=READERS, help=f"page files read at once (default {READERS})")
    p.add_argument("--no-garbled", action="store_true", help="skip the garbled-word check (slow on many pages)")
    args = p.parse_args(argv)
    home = args.home.expanduser()
    if (home / DB_NAME).exists():
        print(f"note: {home} has an index (record.db); the units are added beside it", file=sys.stderr)
    refused_all, missing_all = set(), {}
    expected = pdf_pages(args.pdfs) if args.pdfs else None
    for engine in args.engine:
        rows, refused = import_engine(args.out, engine, home, progress=True, expected=expected,
                                      allow_missing=args.allow_missing, resume=args.resume,
                                      readers=args.readers, garbled=not args.no_garbled,
                                      missing=(missing := {}), pdfs=args.pdfs)
        missing_all.update({f"{stem} ({engine})": what for stem, what in missing.items()})
        refused_all.update(refused)
        if not rows:
            print(f"{engine}: nothing new to import" if args.resume else f"{engine}: no pages found")
            continue
        print(f"\n{engine}")
        print(f"  {'file':42} {'pages':>5} {'read':>5} {'numbered':>8} {'index':>6} {'other':>6} {'garbled':>8} {'s/page':>7}")
        for r in rows:
            g = f"{r['garbled_share']:.1%}" if r["garbled_share"] is not None else "-"
            print(f"  {r['file']:42} {r['pages']:>5} {r['ocr_pages']:>5} {r['numbered_pages']:>8} "
                  f"{r['index_pages']:>6} {r['unnumbered_pages']:>6} "
                  f"{g:>8} {r['seconds_per_page']:>7}")
        print(f"  {'all ' + str(len(rows)) + ' files':42} {sum(r['pages'] for r in rows):>5} "
              f"{sum(r['ocr_pages'] for r in rows):>5} {sum(r['numbered_pages'] for r in rows):>8} "
              f"{sum(r['index_pages'] for r in rows):>6} {sum(r['unnumbered_pages'] for r in rows):>6}")
        e = estimate(rows, units_per_hour=args.units_per_hour, pages=args.globe_pages)
        print(f"  whole Globe ({args.globe_pages:,} pages) at {e['seconds_per_page']} s a page: "
              f"about {e['hours']} hours, ${e['dollars']} at {args.units_per_hour} units an hour")
    if refused_all:
        print("\nrefused (file name not understood; rename or tell me the pattern): "
              + ", ".join(sorted(refused_all)))
    for name, what in sorted(missing_all.items()):
        print(f"missing pages: {name}: {what}{'' if args.allow_missing else '; not imported'}")
    return 1 if (args.pdfs and (refused_all or (missing_all and not args.allow_missing))) else 0


if __name__ == "__main__":
    sys.exit(main())
