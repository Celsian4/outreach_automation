"""Record real govinfo samples as test fixtures (run once, on a machine that can reach govinfo).

Usage:

    GOVINFO_API_KEY=... python scripts/record_crec_fixtures.py [--out tests/crecsearch/fixtures]

The key is read from $GOVINFO_API_KEY, else the first line of
~/.config/crecsearch/govinfo_key. It is never written anywhere.

For each era it records, under OUT/<era>/: package-summary.json, granules.json (first
page), <granule>.summary.json and <granule>.htm, plus OUT/<era>/manifest.json.
"""
from __future__ import annotations

import argparse
import itertools
import json
import os
import sys
from datetime import date, timedelta
from pathlib import Path

from crecsearch.govinfo import GovInfo, GovInfoError

KEY_FILE = Path("~/.config/crecsearch/govinfo_key").expanduser()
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
        if summary_of(g["granuleId"]).get("members"):
            return g
    return None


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
        return p["packageId"]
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
            g = pick_pt2(list(itertools.islice(gov.granules(p["packageId"]), 1000)))
            if g:
                return p["packageId"], g
    return None


def _dump(path: Path, obj) -> None:
    path.write_text(json.dumps(obj, indent=2, sort_keys=True, ensure_ascii=False) + "\n", encoding="utf-8")


def record_granule(gov: GovInfo, pkg: str, granule_id: str, out: Path, links: dict) -> bool:
    summary = gov.summary(pkg, granule_id)
    _dump(out / f"{granule_id}.summary.json", summary)
    link = choose_link(summary.get("download") or {})
    if link is None:
        print(f"  {granule_id}: no html/text link in download {sorted(summary.get('download') or {})}")
        return False
    key, url = link
    (out / f"{granule_id}.htm").write_bytes(gov.content(url))
    links[granule_id] = key
    print(f"  {granule_id}: recorded via {key}")
    return True


def record_era(gov: GovInfo, era: str, out_root: Path) -> dict:
    collection, start, end = ERAS[era]
    out = out_root / era
    out.mkdir(parents=True, exist_ok=True)
    print(f"{era}: looking for a package in {start}..{end}")
    pkg = first_package(gov, collection, start, end)
    if pkg is None:
        print(f"{era}: no package found; skipped")
        return {"era": era, "package": None, "granules": [], "link_keys": {}}
    print(f"{era}: package {pkg}")
    _dump(out / "package-summary.json", gov.summary(pkg))
    listing = list(itertools.islice(gov.granules(pkg), 1000))
    _dump(out / "granules.json", {"granules": listing})
    links: dict = {}
    chosen: list[str] = []

    def add(g: dict | None, what: str) -> None:
        if g is None:
            print(f"  no {what} granule found")
        elif record_granule(gov, pkg, g["granuleId"], out, links):
            chosen.append(g["granuleId"])

    if era == "CRECB-1873":
        add(pick_granule(listing, "SENATE"), "Senate")
    elif era == "CRECB-1935":
        add(pick_granule(listing, "HOUSE"), "House")
    elif era == "CRECB-2005":
        add(pick_granule(listing, None), "article")
    else:
        add(pick_with_members(listing, lambda gid: gov.summary(pkg, gid)), "Senate-with-members")
        found = find_pt2(gov, collection, start, pkg, listing)
        if found is None:
            print("  no pt2 granule within the first 30 days; skipped")
        else:
            pkg2, g = found
            if pkg2 != pkg:
                print(f"  pt2 granule found in {pkg2}")
                _dump(out / "package-summary.pt2.json", gov.summary(pkg2))
            if record_granule(gov, pkg2, g["granuleId"], out, links):
                chosen.append(g["granuleId"])
    manifest = {"era": era, "package": pkg, "recorded": date.today().isoformat(),
                "granules": chosen, "link_keys": links}
    _dump(out / "manifest.json", manifest)
    return manifest


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("--out", type=Path, default=Path("tests/crecsearch/fixtures"))
    args = ap.parse_args(argv)
    gov = GovInfo(load_key(os.environ))
    try:
        for era in ERAS:
            record_era(gov, era, args.out)
    except GovInfoError as e:
        print(f"govinfo error: {e}", file=sys.stderr)
        return 2
    print("done")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
