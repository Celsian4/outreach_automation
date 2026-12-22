"""Import the AI OCR trial's page JSON (scripts/ocr_pdfs.py) into a test index home.

    python crecsearch/scripts/import_ocr.py OUT HOME [--engine paddle dots pdftext]
        [--units-per-hour 1.71] [--globe-pages 115000]

OUT is ocr_pdfs.py's output folder (OUT/<pdf name>/<engine>/p0001.json); HOME a separate index
home, such as ~/CRECSearch-ocrtest (never your main one). Each PDF becomes one unit of source
globe-<engine> at stage downloaded, its raw files written as the Globe source reads them: the
header blocks are each page's head, the other blocks (footers left out) its text. The session
and the Appendix come from the file name (congress-33-session-1-part-1, ...-appendix, ...); a
name it can't read is refused and listed, never guessed. A page that failed on Colab is kept as
an empty leaf, so leaf n is always PDF page n + 1. Each leaf keeps every block's box and where its
text sits in the unit's text (for highlighting on the scan later). Running it again rewrites
the same units.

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
from datetime import date
from pathlib import Path

from crecsearch import indexer
from crecsearch.index import DB_NAME
from crecsearch.progress import Progress
from crecsearch.sources import RawUnit, UnitRef, get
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
L4_UNITS_PER_HOUR = 4.82  # Colab units an hour for an L4 (mccormickml.com, 2024); pass --units-per-hour for another

_NAME = re.compile(r"congress-(\d{1,2})-(?:session-(\d)|(?:senate-)?special-session(?:-\d)?)"
                   r"(?:-(appendix))?(?:-part-(\d{1,2}))?(?:-(appendix))?")
_LEAD = re.compile(r"^\[?(\d{1,4})[.,;:\]]*\s+(\S.*)$")
_TRAIL = re.compile(r"^(.*\S)\s+(\[?\d{1,4}[.,;:\]]*)$")
_MONTH = re.compile(r"\b(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\.?,?$", re.IGNORECASE)
_ENDS = ".!?:;\"'”’)]"
_TAG = re.compile(r"<[^>]+>")
BODY = ("title", "text", "footnote", "table", "other")


def parse_name(stem: str) -> tuple[int, int, int | None, bool] | None:
    """(congress, session (0: the Senate's special session), part, appendix) from a PDF's name."""
    m = _NAME.fullmatch(stem)
    if not m or (m.group(3) and m.group(5)):
        return None
    congress, session = int(m.group(1)), int(m.group(2) or 0)
    if not session_span(congress, session):
        return None
    return congress, session, int(m.group(4)) if m.group(4) else None, bool(m.group(3) or m.group(5))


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


def import_engine(out: Path, engine: str, home: Path, *, progress: bool = False
                  ) -> tuple[list[dict], list[str]]:
    """Write each PDF's pages for `engine` as a unit of globe-<engine> in `home`; returns
    (one summary row per file, the file names refused)."""
    out, home = Path(out).expanduser(), Path(home).expanduser()
    source = f"globe-{engine}"
    src = get(source)
    rows, refused, listed = [], [], []
    for folder in sorted(p for p in out.iterdir() if (p / engine).is_dir()):
        stem = folder.name
        found = parse_name(stem)
        if found is None:
            refused.append(stem)
            continue
        congress, session, part, appendix = found
        pages = {}
        for f in (folder / engine).glob("p*.json"):
            m = re.fullmatch(r"p(\d{4})\.json", f.name)
            if m:
                pages[int(m.group(1))] = json.loads(f.read_text())
        if not pages:
            continue
        last = max(pages)
        info, texts = [], []
        bar = _Bar(last, f"{engine} {stem}", enabled=progress)
        for n in range(1, last + 1):
            bar.update()
            head, body, boxes = page_layout(pages[n]) if n in pages else ([], "", [])
            offset = sum(len(t) + 1 for t in texts)  # spans in the unit's whole text ("\f" joined)
            for box in boxes:
                if box["span"]:
                    box["span"] = [box["span"][0] + offset, box["span"][1] + offset]
            info.append({"leaf": n - 1, "ia": "", "head": head, "columns": 0, "boxes": boxes,
                         "size": [pages.get(n, {}).get("width"), pages.get(n, {}).get("height")],
                         "words": len(body.split()), "dropped": 0,
                         "ocr": n in pages, "truncated": bool(pages.get(n, {}).get("truncated"))})
            texts.append(body)
        start = session_span(congress, session)[0]
        name = (f"Congressional Globe, {congress}th Congress, "
                + (f"session {session}" if session else "special session")
                + (f", part {part}" if part else "") + (", Appendix" if appendix else ""))
        summary = {"identifier": stem, "title": name, "date": start.isoformat(),
                   "year": str(start.year), "volume": "", "pages": info,
                   "session": [congress, session], "appendix": appendix,
                   "pdf_url": PDF_URL.format(stem=stem), "engine": engine,
                   "model": next(iter(pages.values())).get("model", "")}
        bar.close()
        ref = UnitRef(source, stem, stem)
        raw = RawUnit(ref, summary, "\f".join(texts).encode("utf-8"))
        indexer._write_raw(home, raw)
        listed.append((stem, stem, start.year))
        try:
            numbered = sum(1 for x in src._pages(raw) if info[x["leaf"]]["ocr"])
        except ValueError:
            numbered = 0
        secs = [float(p.get("seconds") or 0) for p in pages.values()]
        rows.append({"file": stem, "engine": engine, "pages": last, "ocr_pages": len(pages),
                     "numbered_pages": numbered, "truncated": sum(i["truncated"] for i in info),
                     "garbled_share": _garbled_share(texts),
                     "seconds_per_page": round(sum(secs) / len(secs), 2)})
    if listed:
        home.mkdir(parents=True, exist_ok=True)
        with Progress(home / indexer.PROGRESS_NAME) as progress:
            years = [y for _, _, y in listed]
            progress.add_listed(source, date(min(years), 1, 1), date(max(years), 12, 31), listed)
            for stem, _, _ in listed:
                progress.retry([(source, stem, "downloaded")])
    return rows, refused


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
    args = p.parse_args(argv)
    home = args.home.expanduser()
    if (home / DB_NAME).exists():
        print(f"note: {home} has an index (record.db); the units are added beside it", file=sys.stderr)
    refused_all = set()
    for engine in args.engine:
        rows, refused = import_engine(args.out, engine, home, progress=True)
        refused_all.update(refused)
        if not rows:
            print(f"{engine}: no pages found")
            continue
        print(f"\n{engine}")
        print(f"  {'file':42} {'pages':>5} {'read':>5} {'numbered':>8} {'garbled':>8} {'s/page':>7}")
        for r in rows:
            g = f"{r['garbled_share']:.1%}" if r["garbled_share"] is not None else "-"
            print(f"  {r['file']:42} {r['pages']:>5} {r['ocr_pages']:>5} {r['numbered_pages']:>8} "
                  f"{g:>8} {r['seconds_per_page']:>7}")
        e = estimate(rows, units_per_hour=args.units_per_hour, pages=args.globe_pages)
        print(f"  whole Globe ({args.globe_pages:,} pages) at {e['seconds_per_page']} s a page: "
              f"about {e['hours']} hours, ${e['dollars']} at {args.units_per_hour} units an hour")
    if refused_all:
        print("\nrefused (file name not understood; rename or tell me the pattern): "
              + ", ".join(sorted(refused_all)))
    return 0


if __name__ == "__main__":
    sys.exit(main())
