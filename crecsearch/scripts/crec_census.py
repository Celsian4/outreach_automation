"""Estimate the size of the Congressional Record on govinfo (packages, granules, words, passages).

Usage (from the repo root, no install needed):

    GOVINFO_API_KEY=... python scripts/crec_census.py [--sample-pct 1] [--granule-sample 10] \
        [--pdf-per-decade 3] [--max-requests 20000]

Per decade and collection it counts packages (via /published), samples --sample-pct percent
of the packages to count granules, and measures the HTML (else any htm/txt-named download key) size of --granule-sample percent of
the granules of those packages (at least --min-sizes of them when that many exist; rows with
fewer are flagged LOW). Totals are extrapolated: words = bytes / 6 and passages = words / 300.
Granules with no htm/txt link (bound volumes before 2000 offer only mods/pdf/premis/zip) are
measured instead from --pdf-per-decade of their PDFs (evenly spaced; text layer via
crecsearch.pdftext, words counted directly); such rows are marked pdf-estimated, and in a mixed
decade the two means are weighted by how many sampled granules had each kind of link.
The key is read as in record_crec_fixtures.py. Exit 0 only if every decade completed; if the
request cap or a govinfo error interrupts a decade, that row and the TOTAL line say PARTIAL
and the exit code is 2.
"""
from __future__ import annotations

import argparse
import math
import os
import sys
from dataclasses import dataclass
from datetime import date
from pathlib import Path

# `python scripts/x.py` puts only scripts/ on sys.path; add crecsearch/src so `crecsearch` imports
# without installing the package.
sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))

from crecsearch.govinfo import GovInfo, GovInfoError  # noqa: E402
from crecsearch.pdftext import PdfTextError, pdf_text  # noqa: E402
from record_crec_fixtures import choose_link, load_key, need  # noqa: E402

COLLECTIONS = (("CRECB", 1873), ("CREC", 1994))
BYTES_PER_WORD = 6
WORDS_PER_PASSAGE = 300
MIN_SIZES = 30
PDF_PER_DECADE = 3


class BudgetExceeded(Exception):
    """The --max-requests cap was reached."""


class Budget:
    def __init__(self, cap: int):
        self.cap, self.used = cap, 0

    def spend(self) -> None:
        if self.used >= self.cap:
            raise BudgetExceeded(f"reached --max-requests={self.cap}")
        self.used += 1


@dataclass
class Estimate:
    granules: float
    words: float
    passages: float


def decades(first_year: int, last_year: int) -> list[tuple[int, int]]:
    """Decade spans (start, end) covering first_year..last_year, clipped at both ends."""
    out, y = [], first_year
    while y <= last_year:
        end = min(y - y % 10 + 9, last_year)
        out.append((y, end))
        y = end + 1
    return out


def sample_every(items: list, pct: float) -> list:
    """Evenly spaced sample of about pct percent of items; at least one if any."""
    if not items:
        return []
    step = max(1, round(100 / pct))
    return items[::step]


def sample_at_least(items: list, pct: float, minimum: int) -> list:
    """Evenly spaced sample of ceil(pct%) of items, but at least min(minimum, len(items))."""
    n = min(len(items), max(math.ceil(len(items) * pct / 100), minimum))
    if n == 0:
        return []
    return [items[i * len(items) // n] for i in range(n)]


def extrapolate(packages: int, sampled_packages: int, sampled_granules: int, mean_bytes: float) -> Estimate:
    """Scale granules per sampled package to all packages, then bytes to words and passages."""
    if not sampled_packages:
        return Estimate(0, 0, 0)
    granules = packages * sampled_granules / sampled_packages
    words = granules * mean_bytes / BYTES_PER_WORD
    return Estimate(granules, words, words / WORDS_PER_PASSAGE)


def census_decade(gov: GovInfo, budget: Budget, collection: str, start: int, end: int,
                  sample_pct: float, granule_pct: float = 10.0, min_sizes: int = MIN_SIZES,
                  pdf_per_decade: int = PDF_PER_DECADE) -> dict:
    """One row. If the budget or govinfo interrupts, the row holds what was counted and `partial` says why.

    Sampled granules with no htm/txt link but a pdfLink are measured from pdf_per_decade of their PDFs
    (words counted in the extracted text, stored as byte equivalents: words * BYTES_PER_WORD)."""
    packages: list[str] = []
    sampled: list[str] = []
    granule_ids: list[tuple[str, str]] = []
    sizes: list[int] = []
    unmatched: set[tuple[str, ...]] = set()  # download key lists of summaries with no html/text-ish link
    pdf_only: list[str] = []  # pdfLink urls of sampled granules with no html/text-ish link
    pdf_bytes: list[float] = []  # byte equivalents of the PDFs' word counts
    pdf_failed = 0
    partial = None
    try:
        budget.spend()
        for p in gov.published(collection, date(start, 1, 1), date(end, 12, 31)):
            if packages and len(packages) % 1000 == 0:
                budget.spend()  # the client fetches one page per 1000 entries
            packages.append(need(p, "packageId", "published entry"))
        sampled = sample_every(packages, sample_pct)
        for pkg in sampled:
            budget.spend()
            granule_ids += [(pkg, need(g, "granuleId", "granule listing entry")) for g in gov.granules(pkg)]
        for pkg, gid in sample_at_least(granule_ids, granule_pct, min_sizes):
            budget.spend()
            download = gov.summary(pkg, gid).get("download") or {}
            link = choose_link(download)
            if link is None:
                unmatched.add(tuple(sorted(download)))
                if download.get("pdfLink"):
                    pdf_only.append(download["pdfLink"])
            else:
                budget.spend()
                sizes.append(len(gov.content(link[1])))
        for url in sample_at_least(pdf_only, 0.0, pdf_per_decade):
            budget.spend()
            try:
                words = len(pdf_text(gov.content(url)).split())
            except GovInfoError as e:
                if e.transient:
                    raise
                pdf_failed += 1
                print(f"  PDF failed: {e}")
            except PdfTextError as e:
                pdf_failed += 1
                print(f"  PDF failed: {e}")
            else:
                pdf_bytes.append(words * BYTES_PER_WORD)
    except (BudgetExceeded, GovInfoError) as e:
        partial = str(e)
    mean = sum(sizes) / len(sizes) if sizes else 0.0
    method = "text"
    if pdf_bytes:
        method = "pdf-estimated"
        pdf_mean = sum(pdf_bytes) / len(pdf_bytes)
        mean = (len(sizes) * mean + len(pdf_only) * pdf_mean) / (len(sizes) + len(pdf_only))
    est = extrapolate(len(packages), len(sampled), len(granule_ids), mean)
    return {"collection": collection, "span": f"{start}-{end}", "packages": len(packages),
            "sampled_packages": len(sampled), "sizes": len(sizes), "granules": est.granules,
            "mean_bytes": mean, "words": est.words, "passages": est.passages, "partial": partial,
            "unmatched_keys": sorted(unmatched), "method": method, "pdf_sizes": len(pdf_bytes),
            "pdf_failed": pdf_failed}


def format_table(rows: list[dict], min_sizes: int = MIN_SIZES, not_run: list[str] | None = None) -> str:
    head = (f"{'collection':<10} {'years':<10} {'packages':>9} {'pkg smpl':>8} {'sizes':>6} {'granules':>10} "
            f"{'mean htm B':>11} {'words':>14} {'passages':>11}  note")
    lines = [head, "-" * len(head)]
    for r in rows:
        note = []
        if r.get("method") == "pdf-estimated":
            note.append(f"pdf-estimated: {r['pdf_sizes']} PDFs")
        elif r["sizes"] < min_sizes:
            note.append(f"LOW: {r['sizes']} sizes < {min_sizes}")
        if r.get("pdf_failed"):
            note.append(f"{r['pdf_failed']} PDFs failed")
        if r["partial"]:
            note.append(f"PARTIAL: {r['partial']}")
        lines.append(f"{r['collection']:<10} {r['span']:<10} {r['packages']:>9,} {r['sampled_packages']:>8,} "
                     f"{r['sizes']:>6,} {r['granules']:>10,.0f} {r['mean_bytes']:>11,.0f} {r['words']:>14,.0f} "
                     f"{r['passages']:>11,.0f}  {'; '.join(note)}")
    lines.append("-" * len(head))
    total = (f"{'TOTAL':<21} {sum(r['packages'] for r in rows):>9,} {'':>8} {'':>6} "
             f"{sum(r['granules'] for r in rows):>10,.0f} {'':>11} {sum(r['words'] for r in rows):>14,.0f} "
             f"{sum(r['passages'] for r in rows):>11,.0f}")
    partial = [f"{r['collection']} {r['span']}" for r in rows if r["partial"]]
    if partial or not_run:
        total += (f"  PARTIAL, INCOMPLETE: interrupted {', '.join(partial) or 'none'}"
                  + (f"; not run: {', '.join(not_run)}" if not_run else ""))
    lines.append(total)
    return "\n".join(lines)


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("--sample-pct", type=float, default=1.0, help="percent of packages sampled for granule counts")
    ap.add_argument("--granule-sample", type=float, default=10.0,
                    help="percent of the sampled packages' granules whose HTML size is measured")
    ap.add_argument("--min-sizes", type=int, default=MIN_SIZES, help="minimum sizes per decade when available")
    ap.add_argument("--pdf-per-decade", type=int, default=PDF_PER_DECADE,
                    help="PDFs measured per decade for granules with no htm/txt link (0 = none)")
    ap.add_argument("--max-requests", type=int, default=20000, help="safety cap on govinfo requests")
    ap.add_argument("--last-year", type=int, default=date.today().year)
    args = ap.parse_args(argv)
    for name in ("sample_pct", "granule_sample"):
        if not 0 < getattr(args, name) <= 100:
            ap.error(f"--{name.replace('_', '-')} must be in (0, 100]")
    if args.pdf_per_decade < 0:
        ap.error("--pdf-per-decade must be 0 or more")
    gov = GovInfo(load_key(os.environ))
    budget = Budget(args.max_requests)
    rows: list[dict] = []
    spans = [(c, s, e) for c, first in COLLECTIONS for s, e in decades(first, args.last_year)]
    for n, (collection, start, end) in enumerate(spans):
        print(f"{collection} {start}-{end} (requests so far: {budget.used})")
        rows.append(census_decade(gov, budget, collection, start, end, args.sample_pct,
                                  args.granule_sample, args.min_sizes, args.pdf_per_decade))
        if rows[-1]["unmatched_keys"]:
            print(f"  no html/text link in {len(rows[-1]['unmatched_keys'])} distinct download key set(s), "
                  f"{rows[-1]['sizes']} sizes measured; keys seen: {rows[-1]['unmatched_keys']}; "
                  f"{rows[-1]['pdf_sizes']} PDFs measured, {rows[-1]['pdf_failed']} failed")
        if rows[-1]["partial"]:
            print(f"INTERRUPTED in {collection} {start}-{end}: {rows[-1]['partial']}", file=sys.stderr)
            not_run = [f"{c} {s}-{e}" for c, s, e in spans[n + 1:]]
            print(format_table(rows, args.min_sizes, not_run))
            print(f"requests used: {budget.used}")
            return 2
    print(format_table(rows, args.min_sizes))
    print(f"requests used: {budget.used}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
