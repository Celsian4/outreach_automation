"""Record real govinfo samples as test fixtures (run once, on a machine that can reach govinfo).

Usage (from the repo root, no install needed):

    GOVINFO_API_KEY=... python scripts/record_crec_fixtures.py [--out tests/crecsearch/fixtures]

The key is read from $GOVINFO_API_KEY, else the first line of
~/.config/crecsearch/govinfo_key. It is never written anywhere.

For each era it records, under OUT/<era>/: package-summary.json, granules.json (first
page), <granule>.summary.json and <granule>.htm, plus OUT/<era>/manifest.json.
Per era it fetches the first --candidates granules of the wanted class and keeps the one with
the largest body (the first is often a one-line prayer). Exit 0 only if every era recorded a
granule; exit 3 if any did not, 2 on a govinfo error.
"""
from __future__ import annotations

import argparse
import itertools
import json
import os
import sys
from datetime import date, timedelta
from pathlib import Path

# `python scripts/x.py` puts only scripts/ on sys.path; add the repo root so `crecsearch` imports
# without installing the package.
sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from crecsearch.govinfo import GovInfo, GovInfoError  # noqa: E402

KEY_FILE = Path("~/.config/crecsearch/govinfo_key").expanduser()
MIN_CHARS = 2000
CANDIDATES = 10
NO_KEY = "Set GOVINFO_API_KEY to your api.data.gov key."
ARTICLE_CLASSES = ("SENATE", "HOUSE", "EXTENSIONS")
# era -> (collection, sample start, sample end)
ERAS = {
    "CRECB-1873": ("CRECB", date(1873, 3, 1), date(1873, 3, 31)),
    "CRECB-1935": ("CRECB", date(1935, 3, 1), date(1935, 3, 31)),
    "CRECB-2005": ("CRECB", date(2005, 3, 1), date(2005, 3, 31)),
    "CREC-2025": ("CREC", date(2025, 9, 1), date(2025, 9, 30)),
}


def load_key(env, key_file: Path = KEY_FILE) -> str:
    """The api key from the environment, else the first line of key_file; exit 1 if neither."""
    key = (env.get("GOVINFO_API_KEY") or "").strip()
    if not key and Path(key_file).is_file():
        lines = Path(key_file).read_text().splitlines()
        key = lines[0].strip() if lines else ""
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


def pick_granule(listing: list[dict], section: str | None) -> dict | None:
    """First granule of the given class (SENATE/HOUSE/...); None means any article class."""
    for g in listing:
        cls = (g.get("granuleClass") or "").upper()
        if (section is None and cls in ARTICLE_CLASSES) or (section is not None and cls == section):
            return g
    return None


def pick_with_members(listing: list[dict], summary_of) -> dict | None:
    """First Senate granule whose summary has a non-empty `members` list."""
    for g in listing:
        if (g.get("granuleClass") or "").upper() != "SENATE":
            continue
        if summary_of(need(g, "granuleId", "granule listing entry")).get("members"):
            return g
    return None


def candidates_fn(listing: list[dict], section: str | None, n: int) -> list[dict]:
    """The first n granules of the given class (None = any article class)."""
    out = []
    for g in listing:
        cls = (g.get("granuleClass") or "").upper()
        if (section is None and cls in ARTICLE_CLASSES) or (section is not None and cls == section):
            out.append(g)
            if len(out) == n:
                break
    return out


def candidates_with_members(listing: list[dict], summary_of, n: int) -> list[dict]:
    """The first n Senate granules whose summary has a non-empty `members` list."""
    out = []
    for g in listing:
        if (g.get("granuleClass") or "").upper() != "SENATE":
            continue
        if summary_of(need(g, "granuleId", "granule listing entry")).get("members"):
            out.append(g)
            if len(out) == n:
                break
    return out


def is_pt2(granule_id: str) -> bool:
    return "pt2" in granule_id


def pick_pt2(listing: list[dict]) -> dict | None:
    for g in listing:
        if is_pt2(g.get("granuleId", "")):
            return g
    return None


def choose_link(download: dict) -> tuple[str, str] | None:
    """(key, url) of the HTML link if offered, else the text link, else None."""
    for key in ("htmLink", "txtLink"):
        if download.get(key):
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


def fetch_granule(gov: GovInfo, pkg: str, granule_id: str) -> tuple[dict, str, bytes] | None:
    """(summary, link key, body) of a granule, or None (with a message) if it offers no html/text link."""
    summary = gov.summary(pkg, granule_id)
    link = choose_link(summary.get("download") or {})
    if link is None:
        print(f"  {granule_id}: no html/text link in download {sorted(summary.get('download') or {})}")
        return None
    return summary, link[0], gov.content(link[1])


def body_warnings(granule_id: str, body: bytes) -> list[str]:
    """Reasons the chosen body is a poor fixture (short, or not HTML/<pre> text)."""
    warnings = []
    text = body.decode("utf-8", errors="replace")
    if len(text) < MIN_CHARS:
        warnings.append(f"{granule_id}: body is {len(text):,} chars, under {MIN_CHARS:,}")
    low = text.lower()
    if "<html" not in low and "<pre" not in low and "<body" not in low:
        warnings.append(f"{granule_id}: body does not look like HTML or <pre> text")
    return warnings


def write_granule(out: Path, granule_id: str, summary: dict, key: str, body: bytes, links: dict) -> None:
    _dump(out / f"{granule_id}.summary.json", summary)
    (out / f"{granule_id}.htm").write_bytes(body)
    links[granule_id] = key


def describe_listing(listing: list[dict]) -> None:
    """Print what the granule listing actually looked like, for a failed pick."""
    print(f"  granuleClass values seen: {sorted({str(g.get('granuleClass')) for g in listing})}")
    print(f"  keys of the first listing entry: {sorted(listing[0]) if listing else 'listing is empty'}")
    print(f"  listing count: {len(listing)}")


def record_era(gov: GovInfo, era: str, out_root: Path, candidates: int = CANDIDATES) -> dict:
    """Record one era; the manifest's `ok` says whether its main (non-pt2) granule was recorded."""
    collection, start, end = ERAS[era]
    out = out_root / era
    out.mkdir(parents=True, exist_ok=True)
    print(f"{era}: looking for a package in {start}..{end}")
    pkg = first_package(gov, collection, start, end)
    if pkg is None:
        print(f"{era}: FAILED, no package found in {start}..{end}")
        return {"era": era, "package": None, "ok": False, "granules": [], "link_keys": {}, "warnings": []}
    print(f"{era}: package {pkg}")
    _dump(out / "package-summary.json", gov.summary(pkg))
    listing = list(itertools.islice(gov.granules(pkg), 1000))
    _dump(out / "granules.json", {"granules": listing})
    links: dict = {}
    chosen: list[str] = []
    warnings: list[str] = []

    def best(cands: list[dict], what: str, pkg_id: str) -> str | None:
        """Record the candidate with the largest body; return its id, or None after diagnostics."""
        got = []
        for g in cands:
            gid = need(g, "granuleId", "granule listing entry")
            fetched = fetch_granule(gov, pkg_id, gid)
            if fetched:
                got.append((len(fetched[2]), gid, fetched))
        if not got:
            print(f"  FAILED: no {what} granule with a usable body among {len(cands)} candidates")
            describe_listing(listing)
            return None
        size, gid, (summary, key, body) = max(got, key=lambda t: t[0])
        write_granule(out, gid, summary, key, body, links)
        for w in body_warnings(gid, body):
            warnings.append(w)
            print(f"  WARNING: {w}")
        print(f"  {gid}: recorded via {key} ({size:,} bytes, largest of {len(got)})")
        return gid

    main_ok = False
    if era == "CRECB-2005":
        gid = best(candidates_fn(listing, None, candidates), "article", pkg)
    elif era == "CRECB-1873":
        gid = best(candidates_fn(listing, "SENATE", candidates), "Senate", pkg)
    elif era == "CRECB-1935":
        gid = best(candidates_fn(listing, "HOUSE", candidates), "House", pkg)
    else:
        gid = best(candidates_with_members(listing, lambda g: gov.summary(pkg, g), candidates),
                   "Senate-with-members", pkg)
    if gid:
        chosen.append(gid)
        main_ok = True
    if era == "CREC-2025":
        found = find_pt2(gov, collection, start, pkg, listing)
        if found is None:
            print("  no pt2 granule within the first 30 days; skipped (optional)")
        else:
            pkg2, g = found
            if pkg2 != pkg:
                print(f"  pt2 granule found in {pkg2}")
                _dump(out / "package-summary.pt2.json", gov.summary(pkg2))
            pid = best([g], "pt2", pkg2)
            if pid:
                chosen.append(pid)
    manifest = {"era": era, "package": pkg, "recorded": date.today().isoformat(), "ok": main_ok,
                "granules": chosen, "link_keys": links, "warnings": warnings}
    _dump(out / "manifest.json", manifest)
    return manifest


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("--out", type=Path, default=Path("tests/crecsearch/fixtures"))
    ap.add_argument("--candidates", type=int, default=CANDIDATES,
                    help="granules of the wanted class to fetch; the largest body is kept")
    args = ap.parse_args(argv)
    gov = GovInfo(load_key(os.environ))
    failed = []
    try:
        for era in ERAS:
            if not record_era(gov, era, args.out, args.candidates)["ok"]:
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
