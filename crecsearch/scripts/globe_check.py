"""Run the Globe source over Internet Archive items already on disk (no network, no index).

    python crecsearch/scripts/globe_check.py ia-sample/raw OUT_DIR

Each item folder holds chocr.html.gz and page_numbers.json (as fetch_sample.py saved them).
Writes OUT_DIR/summary.tsv (per item: pages, kept, debates, passages, first/last citation, or
the error) and OUT_DIR/passages.txt (a few passages per item with citation, chamber and link)."""
from __future__ import annotations

import json
import logging
import re
import random
import sqlite3
import sys
from pathlib import Path

from crecsearch.config import Config
from crecsearch.govinfo import Response
from crecsearch.sources import UnitRef
from crecsearch.sources.globe import GlobeSource


class LocalClient:
    """Serves archive.org URLs from the item folders."""

    def __init__(self, raw: Path):
        self.raw = raw

    def content(self, url: str) -> bytes:
        parts = url.split("archive.org/", 1)[1].split("/")
        if parts[0] == "metadata":
            ident = parts[1]
            d = self.raw / ident
            meta = json.loads((d / "meta.json").read_text()) if (d / "meta.json").exists() else {}
            files = [{"name": f"{ident}_chocr.html.gz"}]
            if (d / "page_numbers.json").exists():
                files.append({"name": f"{ident}_page_numbers.json"})
            return json.dumps({"files": files, "metadata": {
                # the sample's meta.json has no date; archive.org's metadata does (as in the name)
                "title": meta.get("title") or ident, "date": _date(ident, meta),
                "year": str(meta.get("year") or ""), "volume": ""}}).encode()
        ident, name = parts[1], parts[2]
        local = "chocr.html.gz" if name.endswith("_chocr.html.gz") else "page_numbers.json"
        return (self.raw / ident / local).read_bytes()


def _date(ident: str, meta: dict) -> str:
    m = re.search(r"_(\d{4}-\d\d-\d\d)", ident)
    return m.group(1) if m else str(meta.get("date") or meta.get("year") or "")


def main(raw: str, out: str) -> int:
    raw_p, out_p = Path(raw), Path(out)
    out_p.mkdir(parents=True, exist_ok=True)
    logging.basicConfig(filename=out_p / "warnings.log", level=logging.WARNING)
    cfg = Config(sqlite3.connect(":memory:"))
    src, client, rnd = GlobeSource(), LocalClient(raw_p), random.Random(1873)
    rows, samples = ["item\tpages\tkept\tdebates\tpassages\tapp\tchambers\tfirst\tlast\terror"], []
    for d in sorted(p for p in raw_p.iterdir() if p.is_dir()):
        meta = json.loads((d / "meta.json").read_text()) if (d / "meta.json").exists() else {}
        if meta.get("source", "globe") != "globe":
            continue
        ident = d.name
        try:
            rawu = src.fetch(client, UnitRef("globe", ident, ident))
            unit = src.parse(rawu)
            debates = src.split(unit, rawu, cfg)
            ps = [p for _, pp in debates for p in pp]
            kept = len(src._pages(rawu))
            chambers = {}
            for deb, pp in debates:
                chambers[deb.chamber] = chambers.get(deb.chamber, 0) + len(pp)
            rows.append(f"{ident}\t{len(rawu.summary['pages'])}\t{kept}\t{len(debates)}\t{len(ps)}\t"
                        f"{sum('App.' in p.citation for p in ps)}\t"
                        f"{chambers}\t{ps[0].citation if ps else ''}\t{ps[-1].citation if ps else ''}\t")
            for deb, p in rnd.sample([(deb, p) for deb, pp in debates for p in pp], min(3, len(ps))):
                samples.append(f"=== {p.citation} | {deb.chamber} | {deb.heading[:80]}\n{p.pdf_url}\n{p.text}\n")
        except Exception as e:  # report and go on
            rows.append(f"{ident}\t\t\t\t\t\t\t\t\t{type(e).__name__}: {e}")
        print(rows[-1], flush=True)
    (out_p / "summary.tsv").write_text("\n".join(rows) + "\n")
    (out_p / "passages.txt").write_text("\n".join(samples))
    return 0


if __name__ == "__main__":
    sys.exit(main(*sys.argv[1:3]))
