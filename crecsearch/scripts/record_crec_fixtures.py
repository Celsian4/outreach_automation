"""Record real govinfo samples as test fixtures (run once, on a machine that can reach govinfo).

Usage (from the repo root, no install needed):

    GOVINFO_API_KEY=... python scripts/record_crec_fixtures.py [--out tests/fixtures]

The key is read from $GOVINFO_API_KEY, else the first line of
~/.config/crecsearch/govinfo_key. It is never written anywhere.

For each era it records, under OUT/<era>/: package-summary.json, granules.json (first
page), <granule>.summary.json and <granule>.htm, plus OUT/<era>/manifest.json.
Bound volumes before 2000 offer no htm/txt (only mods/pdf/premis/zip links): then the first
candidate's zip is inspected for an .htm/.txt member (only with --zip); if it has none, later
candidates skip the zip, and the PDF's text layer (from the zip's PDF, else pdfLink) is extracted
with crecsearch.pdftext and saved as <granule>.pdf.txt (pages separated by form feeds), plus the
raw <granule>.pdf when under 2 MB. The manifest records link key, extractor and PDF page count.
Per era it fetches the first --candidates granules of the wanted class and keeps the one with
the largest body (the first is often a one-line prayer). Exit 0 only if every era recorded a
granule; exit 3 if any did not, 2 on a govinfo error.
"""
from __future__ import annotations

import argparse
import io
import itertools
import json
import os
import sys
import zipfile
from dataclasses import dataclass
from datetime import date, timedelta
from pathlib import Path

# `python scripts/x.py` puts only scripts/ on sys.path; add crecsearch/src so `crecsearch` imports
# without installing the package.
sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))

from crecsearch.govinfo import KEY_FILE, NO_KEY, GovInfo, GovInfoError  # noqa: E402
from crecsearch.govinfo import load_key as _load_key  # noqa: E402
from crecsearch.pdftext import PdfTextError, pdf_pages  # noqa: E402

MIN_CHARS = 2000
CANDIDATES = 10
PACKAGES = 10  # CREC-2025: packages of the month tried for a Senate granule with members
ARTICLE_CLASSES = ("SENATE", "HOUSE", "EXTENSIONS")
PDF_SAVE_MAX = 2 * 1024 * 1024  # raw PDFs at least this big are not kept in the fixtures
ZIP_MEMBER_MAX = 200 * 1024 * 1024  # zip members bigger than this (uncompressed) are not read
TEXT_SUFFIXES = (".htm", ".html", ".txt")
# era -> (collection, sample start, sample end)
ERAS = {
    "CRECB-1873": ("CRECB", date(1873, 3, 1), date(1873, 3, 31)),
    "CRECB-1935": ("CRECB", date(1935, 3, 1), date(1935, 3, 31)),
    "CRECB-2005": ("CRECB", date(2005, 3, 1), date(2005, 3, 31)),
    "CREC-2025": ("CREC", date(2025, 9, 1), date(2025, 9, 30)),
}


def load_key(env, key_file: Path = KEY_FILE) -> str:
    """The api key from the environment, else the first line of key_file; exit 1 if neither."""
    key = _load_key(env, key_file)
    if not key:
        print(NO_KEY, file=sys.stderr)
        raise SystemExit(1)
    return key


def need(entry: dict, key: str, what: str):
    """entry[key], or exit naming the keys actually present (the API shape is assumed, not verified)."""
    if key not in entry:
        raise SystemExit(f"{what} has no {key!r}; keys present: {sorted(entry)}. "
                         f"The govinfo response shape differs from the assumption; adjust the script.")
    return entry[key]


TITLE_PREFIXES = (("senate:", "SENATE"), ("house of representatives:", "HOUSE"),
                  ("extensions of remarks:", "EXTENSIONS"), ("extension of remarks:", "EXTENSIONS"))


def section_of(g: dict) -> str | None:
    """SENATE/HOUSE/EXTENSIONS/DAILYDIGEST of a listing entry.

    Old bound volumes (GPO-CRECB-<year>-pt<N>-v<vol>) label every granule CONTENT, so when the
    class is not a section name the chamber comes from the title prefix ("Senate: March 4, 1873");
    the day-level granule ("March 4, 1873") has no prefix and is None.
    """
    cls = (g.get("granuleClass") or "").upper()
    if cls in ARTICLE_CLASSES or cls == "DAILYDIGEST":
        return cls
    title = (g.get("title") or "").strip().lower()
    for prefix, section in TITLE_PREFIXES:
        if title.startswith(prefix):
            return section
    return None


def is_senate(g: dict) -> bool:
    """Senate granule of the daily record: class SENATE, or an id with the -PgS page prefix.

    Not the title: CREC-2025-09-23-pt1-PgH4491 is titled "Senate" but is a HOUSE granule.
    """
    return (g.get("granuleClass") or "").upper() == "SENATE" or "-PgS" in (g.get("granuleId") or "")


def candidates_fn(listing: list[dict], section: str | None, n: int) -> list[dict]:
    """The first n granules of the given section (None = any article section)."""
    out = []
    for g in listing:
        sec = section_of(g)
        if (section is None and sec in ARTICLE_CLASSES) or (section is not None and sec == section):
            out.append(g)
            if len(out) == n:
                break
    return out


def pick_granule(listing: list[dict], section: str | None) -> dict | None:
    """First granule of the given section (SENATE/HOUSE/...); None means any article section."""
    got = candidates_fn(listing, section, 1)
    return got[0] if got else None


def candidates_with_members(listing: list[dict], summary_of, n: int) -> list[dict]:
    """The first n Senate granules whose summary has a non-empty `members` list."""
    out = []
    for g in listing:
        if not is_senate(g):
            continue
        if summary_of(need(g, "granuleId", "granule listing entry")).get("members"):
            out.append(g)
            if len(out) == n:
                break
    return out


def pick_with_members(listing: list[dict], summary_of) -> dict | None:
    got = candidates_with_members(listing, summary_of, 1)
    return got[0] if got else None


def is_pt2(granule_id: str) -> bool:
    return "pt2" in granule_id


def pick_pt2(listing: list[dict]) -> dict | None:
    for g in listing:
        if is_pt2(g.get("granuleId", "")):
            return g
    return None


def choose_link(download: dict) -> tuple[str, str] | None:
    """(key, url) of the HTML link if offered, else the text link, else any other key whose name
    contains "htm" or "txt" (not pdf; sorted, htm first), else None."""
    for key in ("htmLink", "txtLink"):
        if download.get(key):
            return key, download[key]
    for word in ("htm", "txt"):
        for key in sorted(download):
            low = key.lower()
            if word in low and "pdf" not in low and isinstance(download[key], str) and download[key]:
                return key, download[key]
    return None


def first_package(gov: GovInfo, collection: str, start: date, end: date) -> str | None:
    for p in gov.published(collection, start, end):
        return need(p, "packageId", "published entry")
    return None


def find_pt2(gov: GovInfo, collection: str, start: date, pkg: str, listing: list[dict],
             days: int = 30) -> tuple[str, dict] | None:
    """(package, granule) of the first pt2-style granule in `pkg` or a package of the next `days` days."""
    g = pick_pt2(listing)
    if g:
        return pkg, g
    for n in range(1, days + 1):
        day = start + timedelta(days=n)
        for p in gov.published(collection, day, day):
            pid = need(p, "packageId", "published entry")
            g = pick_pt2(list(itertools.islice(gov.granules(pid), 1000)))
            if g:
                return pid, g
    return None


def _dump(path: Path, obj) -> None:
    path.write_text(json.dumps(obj, indent=2, sort_keys=True, ensure_ascii=False) + "\n", encoding="utf-8")


@dataclass
class Body:
    """A granule body: htm/txt bytes, or (pages set) a PDF's extracted text as UTF-8."""
    key: str                    # download key used (htmLink, txtLink, zipLink, pdfLink, ...)
    data: bytes
    extractor: str              # "direct", "zip:<member>", "pypdf" or "zip:<member>+pypdf"
    pdf: bytes | None = None
    pages: int | None = None


@dataclass
class Fallback:
    """Per-era state of the no-htm/txt fallback: the zip is inspected until one shows no text."""
    try_zip: bool = True


def zip_member(data: bytes, granule_id: str, suffixes: tuple[str, ...]) -> tuple[str, bytes] | None:
    """(name, bytes) of a member with one of the suffixes, preferring names with the granule id."""
    try:
        z = zipfile.ZipFile(io.BytesIO(data))
        infos = [i for i in z.infolist() if not i.is_dir() and i.filename.lower().endswith(suffixes)
                 and i.file_size <= ZIP_MEMBER_MAX]
        if not infos:
            return None
        infos.sort(key=lambda i: (granule_id not in i.filename, i.filename))
        return infos[0].filename, z.read(infos[0])
    except (zipfile.BadZipFile, OSError, RuntimeError) as e:
        print(f"  {granule_id}: zip unreadable ({type(e).__name__}: {e})")
        return None


def zip_names(data: bytes) -> list[str]:
    try:
        return zipfile.ZipFile(io.BytesIO(data)).namelist()
    except (zipfile.BadZipFile, OSError):
        return []


def pdf_fallback(gov: GovInfo, granule_id: str, download: dict, fb: Fallback) -> Body | None:
    """Text for a granule with no htm/txt link: a text member of its zip, else its PDF's text layer.

    Raises GovInfoError (download failed) or PdfTextError (unreadable PDF)."""
    pdf, key, extractor = None, None, None
    if fb.try_zip and download.get("zipLink"):
        data = gov.content(download["zipLink"])
        found = zip_member(data, granule_id, TEXT_SUFFIXES)
        if found:
            print(f"  {granule_id}: using {found[0]} from zipLink ({len(found[1]):,} bytes)")
            return Body("zipLink", found[1], f"zip:{found[0]}")
        fb.try_zip = False
        print(f"  {granule_id}: zip has no .htm/.txt (members: {zip_names(data)}); "
              f"later candidates skip the zip")
        member = zip_member(data, granule_id, (".pdf",))
        if member:
            pdf, key, extractor = member[1], "zipLink", f"zip:{member[0]}+pypdf"
    if pdf is None:
        if not download.get("pdfLink"):
            print(f"  {granule_id}: no pdfLink either")
            return None
        pdf, key, extractor = gov.content(download["pdfLink"]), "pdfLink", "pypdf"
    pages = pdf_pages(pdf)
    text = "\f".join(pages)
    print(f"  {granule_id}: {len(text):,} chars of text from {len(pages)} PDF pages ({len(pdf):,} bytes) "
          f"via {key}")
    return Body(key, text.encode("utf-8"), extractor, pdf=pdf, pages=len(pages))


def fetch_granule(gov: GovInfo, pkg: str, granule_id: str,
                  fb: Fallback | None = None) -> tuple[dict, Body | None]:
    """(summary, body). With no html/text link the full download key list is printed and the PDF
    fallback is tried; body is None if that fails too. The summary is returned either way."""
    summary = gov.summary(pkg, granule_id)
    download = summary.get("download") or {}
    link = choose_link(download)
    if link is not None:
        return summary, Body(link[0], gov.content(link[1]), "direct")
    print(f"  {granule_id}: no html/text link; download keys: {sorted(download)}")
    if fb is None:
        return summary, None
    try:
        return summary, pdf_fallback(gov, granule_id, download, fb)
    except GovInfoError as e:
        if e.transient:
            raise
        print(f"  {granule_id}: fallback download failed: {e}")
    except PdfTextError as e:
        print(f"  {granule_id}: {e}")
    return summary, None


def body_warnings(granule_id: str, body: bytes, pdf_text: bool = False) -> list[str]:
    """Reasons the chosen body is a poor fixture (short, or, unless PDF text, not HTML/<pre> text)."""
    warnings = []
    text = body.decode("utf-8", errors="replace")
    if len(text) < MIN_CHARS:
        warnings.append(f"{granule_id}: body is {len(text):,} chars, under {MIN_CHARS:,}")
    low = text.lower()
    if not pdf_text and "<html" not in low and "<pre" not in low and "<body" not in low:
        warnings.append(f"{granule_id}: body does not look like HTML or <pre> text")
    return warnings


def new_record() -> dict:
    """Manifest fields filled per recorded granule."""
    return {"link_keys": {}, "extractors": {}, "pdf_pages": {}, "pdf_saved": {}}


def write_granule(out: Path, granule_id: str, summary: dict, body: Body, rec: dict) -> None:
    """Summary JSON plus <id>.htm, or for PDF text <id>.pdf.txt and (under PDF_SAVE_MAX) <id>.pdf."""
    _dump(out / f"{granule_id}.summary.json", summary)
    rec["link_keys"][granule_id] = body.key
    rec["extractors"][granule_id] = body.extractor
    if body.pages is None:
        (out / f"{granule_id}.htm").write_bytes(body.data)
        return
    (out / f"{granule_id}.pdf.txt").write_bytes(body.data)
    rec["pdf_pages"][granule_id] = body.pages
    keep = len(body.pdf) < PDF_SAVE_MAX
    rec["pdf_saved"][granule_id] = keep
    if keep:
        (out / f"{granule_id}.pdf").write_bytes(body.pdf)
    else:
        print(f"  {granule_id}: PDF is {len(body.pdf):,} bytes, not kept (limit {PDF_SAVE_MAX:,})")


def describe_listing(listing: list[dict]) -> None:
    """Print what the granule listing actually looked like, for a failed pick."""
    print(f"  granuleClass values seen: {sorted({str(g.get('granuleClass')) for g in listing})}")
    print(f"  keys of the first listing entry: {sorted(listing[0]) if listing else 'listing is empty'}")
    print(f"  listing count: {len(listing)}")


def first_packages(gov: GovInfo, collection: str, start: date, end: date, n: int) -> list[str]:
    """The first n package ids published in start..end."""
    return [need(p, "packageId", "published entry") for p in itertools.islice(gov.published(collection, start, end), n)]


def record_era(gov: GovInfo, era: str, out_root: Path, candidates: int = CANDIDATES,
               packages: int = PACKAGES, try_zip: bool = False) -> dict:
    """Record one era; the manifest's `ok` says whether its main (non-pt2) granule was recorded.

    CREC-2025 tries up to `packages` packages of the month until one has a Senate granule with members.
    """
    collection, start, end = ERAS[era]
    out = out_root / era
    out.mkdir(parents=True, exist_ok=True)
    print(f"{era}: looking for a package in {start}..{end}")
    pkgs = first_packages(gov, collection, start, end, packages if era == "CREC-2025" else 1)
    if not pkgs:
        print(f"{era}: FAILED, no package found in {start}..{end}")
        return {"era": era, "package": None, "ok": False, "granules": [], "warnings": [], **new_record()}
    links = new_record()
    fb = Fallback(try_zip)
    chosen: list[str] = []
    warnings: list[str] = []
    pkg = pkgs[0]
    gid = None
    for i, pkg in enumerate(pkgs):
        print(f"{era}: package {pkg}")
        pkg_summary = gov.summary(pkg)
        _dump(out / "package-summary.json", pkg_summary)
        listing = list(itertools.islice(gov.granules(pkg), 1000))
        _dump(out / "granules.json", {"granules": listing})
        gid = _record_main(gov, era, out, pkg, pkg_summary, listing, candidates, links, warnings, fb)
        if gid:
            chosen.append(gid)
            break
        if i + 1 < len(pkgs):
            print(f"  trying the next package of the month ({i + 2} of {len(pkgs)})")
    main_ok = gid is not None
    if era == "CREC-2025" and main_ok:
        found = find_pt2(gov, collection, start, pkg, listing)
        if found is None:
            print("  no pt2 granule within the first 30 days; skipped (optional)")
        else:
            pkg2, g = found
            if pkg2 != pkg:
                print(f"  pt2 granule found in {pkg2}")
                _dump(out / "package-summary.pt2.json", gov.summary(pkg2))
            pid = _best(gov, out, [g], "pt2", pkg2, listing, links, warnings, fb)
            if pid:
                chosen.append(pid)
    manifest = {"era": era, "package": pkg, "recorded": date.today().isoformat(), "ok": main_ok,
                "granules": chosen, **links, "warnings": warnings}
    _dump(out / "manifest.json", manifest)
    return manifest


def _best(gov: GovInfo, out: Path, cands: list[dict], what: str, pkg_id: str, listing: list[dict],
          links: dict, warnings: list[str], fb: Fallback | None = None) -> str | None:
    """Record the candidate with the largest body; return its id, or None after diagnostics.

    Every candidate's summary is saved when none has a body, so the next run shows the right download key.
    """
    got, summaries = [], []
    for g in cands:
        gid = need(g, "granuleId", "granule listing entry")
        summary, body = fetch_granule(gov, pkg_id, gid, fb)
        summaries.append((gid, summary))
        if body is not None:
            got.append((len(body.data), gid, (summary, body)))
    if not got:
        print(f"  FAILED: no {what} granule with a usable body among {len(cands)} candidates")
        describe_listing(listing)
        for gid, summary in summaries:
            _dump(out / f"{gid}.summary.json", summary)
        return None
    size, gid, (summary, body) = max(got, key=lambda t: t[0])
    write_granule(out, gid, summary, body, links)
    for w in body_warnings(gid, body.data, pdf_text=body.pages is not None):
        warnings.append(w)
        print(f"  WARNING: {w}")
    how = body.key if body.extractor == "direct" else f"{body.key}, {body.extractor}"
    print(f"  {gid}: recorded via {how} ({size:,} bytes, largest of {len(got)})")
    return gid


def _record_main(gov: GovInfo, era: str, out: Path, pkg: str, pkg_summary: dict, listing: list[dict],
                 candidates: int, links: dict, warnings: list[str], fb: Fallback | None = None) -> str | None:
    """The era's main granule of this package, or None."""
    if era == "CRECB-2005":
        cands, what = candidates_fn(listing, None, candidates), "article"
    elif era == "CRECB-1873":
        cands, what = candidates_fn(listing, "SENATE", candidates), "Senate"
    elif era == "CRECB-1935":
        cands, what = candidates_fn(listing, "HOUSE", candidates), "House"
    else:
        cands = candidates_with_members(listing, lambda g: gov.summary(pkg, g), candidates)
        what = "Senate-with-members"
    gid = _best(gov, out, cands, what, pkg, listing, links, warnings, fb)
    if gid is None:
        pdl = pkg_summary.get("download") or {}
        print(f"  package summary download keys: {sorted(pdl)}")
        link = choose_link(pdl) if cands else None
        if link:
            body = gov.content(link[1])
            name = f"{pkg}.package.{'htm' if 'htm' in link[0].lower() else 'txt'}"
            (out / name).write_bytes(body)
            print(f"  saved the package-level {link[0]} as {name} ({len(body):,} bytes) for inspection; "
                  f"not counted as a granule fixture")
    return gid


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("--out", type=Path, default=Path(__file__).resolve().parents[1] / "tests" / "fixtures")
    ap.add_argument("--candidates", type=int, default=CANDIDATES,
                    help="granules of the wanted class to fetch; the largest body is kept")
    ap.add_argument("--zip", action="store_true",
                    help="for granules with no htm/txt link, inspect the volume's zipLink first "
                         "(off by default: the zip is the whole volume, 280 MB for 1873)")
    ap.add_argument("--no-zip", action="store_true", help="the default (kept for old commands)")
    args = ap.parse_args(argv)
    gov = GovInfo(load_key(os.environ))
    failed = []
    try:
        for era in ERAS:
            if not record_era(gov, era, args.out, args.candidates, try_zip=args.zip and not args.no_zip)["ok"]:
                failed.append(era)
    except GovInfoError as e:
        print(f"govinfo error: {e}", file=sys.stderr)
        return 2
    if failed:
        print(f"FAILED: no granule recorded for {', '.join(failed)}; see the diagnostics above", file=sys.stderr)
        return 3
    print("done")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
