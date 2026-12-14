"""Estimate the size of the Congressional Record on govinfo (packages, granules, words, passages).

Usage:

    GOVINFO_API_KEY=... python scripts/crec_census.py [--sample-pct 1] [--max-requests 20000]

Per decade and collection it counts packages (via /published), samples --sample-pct percent
of the packages to count granules, and samples --sample-pct percent of those granules to
measure the mean size of their HTML. Totals are extrapolated: words = bytes / 6 and
passages = words / 300. The key is read as in record_crec_fixtures.py.
"""
from __future__ import annotations

import argparse
import os
import sys
from dataclasses import dataclass
from datetime import date

from crecsearch.govinfo import GovInfo, GovInfoError
from record_crec_fixtures import choose_link, load_key

COLLECTIONS = (("CRECB", 1873), ("CREC", 1994))
BYTES_PER_WORD = 6
WORDS_PER_PASSAGE = 300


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


def extrapolate(packages: int, sampled_packages: int, sampled_granules: int, mean_bytes: float) -> Estimate:
    """Scale granules per sampled package to all packages, then bytes to words and passages."""
    if not sampled_packages:
        return Estimate(0, 0, 0)
    granules = packages * sampled_granules / sampled_packages
    words = granules * mean_bytes / BYTES_PER_WORD
    return Estimate(granules, words, words / WORDS_PER_PASSAGE)


def census_decade(gov: GovInfo, budget: Budget, collection: str, start: int, end: int,
                  sample_pct: float) -> dict:
    packages = []
    budget.spend()
    for p in gov.published(collection, date(start, 1, 1), date(end, 12, 31)):
        if packages and len(packages) % 1000 == 0:
            budget.spend()  # the client fetches one page per 1000 entries
        packages.append(p["packageId"])
    sampled = sample_every(packages, sample_pct)
    granule_ids: list[tuple[str, str]] = []
    for pkg in sampled:
        budget.spend()
        granule_ids += [(pkg, g["granuleId"]) for g in gov.granules(pkg)]
    sizes = []
    for pkg, gid in sample_every(granule_ids, sample_pct):
        budget.spend()
        link = choose_link(gov.summary(pkg, gid).get("download") or {})
        if link:
            budget.spend()
            sizes.append(len(gov.content(link[1])))
    mean = sum(sizes) / len(sizes) if sizes else 0.0
    est = extrapolate(len(packages), len(sampled), len(granule_ids), mean)
    return {"collection": collection, "span": f"{start}-{end}", "packages": len(packages),
            "granules": est.granules, "mean_bytes": mean, "words": est.words, "passages": est.passages}


def format_table(rows: list[dict]) -> str:
    head = f"{'collection':<10} {'years':<10} {'packages':>9} {'granules':>10} {'mean htm B':>11} {'words':>14} {'passages':>11}"
    lines = [head, "-" * len(head)]
    for r in rows:
        lines.append(f"{r['collection']:<10} {r['span']:<10} {r['packages']:>9,} {r['granules']:>10,.0f} "
                     f"{r['mean_bytes']:>11,.0f} {r['words']:>14,.0f} {r['passages']:>11,.0f}")
    lines.append("-" * len(head))
    lines.append(f"{'TOTAL':<21} {sum(r['packages'] for r in rows):>9,} {sum(r['granules'] for r in rows):>10,.0f} "
                 f"{'':>11} {sum(r['words'] for r in rows):>14,.0f} {sum(r['passages'] for r in rows):>11,.0f}")
    return "\n".join(lines)


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("--sample-pct", type=float, default=1.0, help="percent of packages/granules sampled")
    ap.add_argument("--max-requests", type=int, default=20000, help="safety cap on govinfo requests")
    ap.add_argument("--last-year", type=int, default=date.today().year)
    args = ap.parse_args(argv)
    if not 0 < args.sample_pct <= 100:
        ap.error("--sample-pct must be in (0, 100]")
    gov = GovInfo(load_key(os.environ))
    budget = Budget(args.max_requests)
    rows: list[dict] = []
    try:
        for collection, first in COLLECTIONS:
            for start, end in decades(first, args.last_year):
                print(f"{collection} {start}-{end} (requests so far: {budget.used})")
                rows.append(census_decade(gov, budget, collection, start, end, args.sample_pct))
    except BudgetExceeded as e:
        print(f"stopped early: {e}; table below is partial", file=sys.stderr)
    except GovInfoError as e:
        print(f"govinfo error: {e}; table below is partial", file=sys.stderr)
    print(format_table(rows))
    print(f"requests used: {budget.used}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
