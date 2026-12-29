"""Check the Record search site against a real index, without writing to the index.

Run it with the code to be checked on the path, for example from a copy in /tmp:

    PYTHONPATH=/tmp/search-website/webapp/src:/tmp/search-website/crecsearch/src:/tmp/search-website/templatemerge/src \\
      .venv/bin/python /tmp/search-website/webapp/scripts/site_check.py --index ~/CRECSearch --out /tmp/search-website-check

It starts the site in this process (local mode, nothing listens on a port) with its own data
folder under --out, and reports, in <out>/report.json and on the screen:

1. Step times: how long the model took to load, the first search after it, three more searches,
   and the same three through `search()` as the Terminal runs it.
2. Same results: for ten questions, whether each tab's first results on the site are the same
   debates, in the same order, as `search()` gives with the same settings.
3. Keyword match: for the same questions, whether `Index.fts` returns the rows of the joined
   query it replaced, and how long each takes, with no filter and with each tab's own filter.
4. Highlights: for the middle passage of each of some years of the scanned bound Record, whether
   it is placed on its page (this downloads their PDFs from GovInfo into the data folder),
   pictures of six of those pages with the bands drawn, and how many scanned passages have a
   link with no page number.
5. Nothing written: the files of the index folder changed since the check began (none expected).
"""
from __future__ import annotations

import argparse
import io
import json
import re
import secrets
import sys
import time
from pathlib import Path
from urllib.parse import unquote

QUESTIONS = [
    "whether the Senate may refuse to seat a Senator whose election by the legislature is disputed",
    "tariff duties on imported wool and woolen manufactures",
    "free coinage of silver at the ratio of sixteen to one",
    "grants of public land to the Pacific railroad companies",
    "pensions for the widows of soldiers of the late war",
    "the power of Congress to regulate commerce among the several States",
    "admission of Kansas under the Lecompton constitution",
    "suspension of the writ of habeas corpus by the President",
    "immigration quotas based on national origin",
    "regulation of child labor in factories and mines",
]
SCANNED_RECORD = "CRECB-scanned"
LOOK_AT = (1874, 1878, 1903, 1907, 1933, 1937)   # the years whose pages are saved as pictures
JOIN = ("SELECT p.id, bm25(passages_fts) AS score FROM passages_fts "
        "JOIN passages p ON p.id = passages_fts.rowid WHERE passages_fts MATCH ?")


def timed(run):
    started = time.perf_counter()
    result = run()
    return result, round((time.perf_counter() - started) * 1000, 1)


def old_join(ix, words, flt, limit):
    """The keyword query as it was before `Index.fts` ranked inside the keyword index."""
    from crecsearch import index as index_mod

    expr = index_mod._match_expression(words)
    if not expr:
        return []
    sql, params = JOIN, [expr]
    if flt.year_from is not None:
        sql, params = sql + " AND p.year >= ?", params + [flt.year_from]
    if flt.year_to is not None:
        sql, params = sql + " AND p.year <= ?", params + [flt.year_to]
    for column, values in (("chamber", flt.chambers), ("source", flt.sources)):
        if values is not None:
            values = sorted(values)
            sql, params = sql + f" AND p.{column} IN ({','.join('?' * len(values))})", params + values
    return [(rowid, -float(score)) for rowid, score in ix.conn.execute(sql + " ORDER BY score, p.id LIMIT ?",
                                                                      params + [limit])]


def shown_debates(page: str) -> list[str]:
    """The debates a results page lists, in order."""
    seen: list[str] = []
    for debate in re.findall(r'href="/record/debate/([^"?]+)\?', page):
        debate = unquote(debate)
        if debate not in seen:
            seen.append(debate)
    return seen


def steps_of(page: str) -> str:
    found = re.search(r'class="(?:muted )?steps">([^<]*)<', page)
    return found.group(1).strip() if found else ""


def main(argv=None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    parser.add_argument("--index", default="~/CRECSearch", help="the index folder; it is only read")
    parser.add_argument("--out", default="/tmp/search-website-check", help="where the report, the pictures and "
                        "the site's own data for this check go (never inside the index folder)")
    parser.add_argument("--pages", type=int, default=30, help="scanned passages to place on their pages "
                        "(each downloads a PDF from GovInfo; 0 skips this part)")
    parser.add_argument("--stand-in-model", action="store_true", help="try the script without the search model "
                        "(results then mean nothing)")
    args = parser.parse_args(argv)
    index = Path(args.index).expanduser().resolve()
    out = Path(args.out).expanduser().resolve()
    if out == index or index in out.parents:
        print("--out is inside the index folder; choose another.", file=sys.stderr)
        return 2
    out.mkdir(parents=True, exist_ok=True)
    marker = out / "marker"
    marker.write_text("made before the check touched the index\n")
    began = marker.stat().st_mtime
    time.sleep(1.1)   # a file changed from now on is newer than the marker on any file system

    from fastapi.testclient import TestClient

    from crecsearch.groups import search_groups
    from crecsearch.index import Index, IndexFilters
    from crecsearch.search import Filters, SearchSettings, query_words, search
    from crecsearch.sources import DEFAULT_REGISTRY
    from webapp.app import create_app
    from webapp.rankings import KeptRankings
    from webapp.search import tab_slug

    factory = None
    if args.stand_in_model:
        from webapp.testing import fake_embedder_factory as factory
    report: dict = {"index": str(index), "code": str(Path(__file__).resolve().parents[2]), "questions": QUESTIONS}
    app = create_app(out / "site-data", secret=secrets.token_urlsafe(32), record_home=index, local=True, warm=True,
                     embedder_factory=factory)
    record, pane = app.state.record, app.state.pane

    def say(text: str) -> None:
        print(text, flush=True)

    with TestClient(app, base_url="http://127.0.0.1:8766", client=("127.0.0.1", 50000)) as site:
        def results(q: str, **params) -> str:
            answer = site.get("/record/results", params={"q": q, **params})
            if answer.status_code != 200:
                raise SystemExit(f"the site answered {answer.status_code} for {q!r}: {answer.text[:300]}")
            return answer.text

        # ---- 1. step times --------------------------------------------------------------------
        say("1. Waiting for the search model to load ...")
        started, status = time.perf_counter(), {}
        while time.perf_counter() - started < 900:
            status = site.get("/record/status").json()
            if status.get("state") != "loading":
                break
            time.sleep(1)
        report["status"] = {**status, "seconds_to_ready": round(time.perf_counter() - started, 1)}
        say(f"   {status.get('text')} (after {report['status']['seconds_to_ready']} s)")
        if status.get("state") != "ready":
            (out / "report.json").write_text(json.dumps(report, indent=1))
            say("   The site is not ready, so nothing else was checked.")
            return 1
        settings = record.settings()
        engine = SearchSettings(meaning_pct=int(settings["search_meaning_pct"]), candidates=int(settings["search_candidates"]),
                                results=int(settings["search_results"]), focus_pct=int(settings["search_focus_pct"]),
                                threshold_pct=int(settings["search_match_threshold_pct"]))
        report["settings"] = {name: value for name, value in settings.items() if name.startswith("search_")}
        ix = Index(index, readonly=True)
        try:
            embedder = record.embedders.get(ix)
            groups = search_groups(DEFAULT_REGISTRY, ix.coverage(), private=settings["search_private_laws"] == "1",
                                   no_index_pages=settings["search_hide_index_pages"] == "1")
            tabs = [(tab_slug(g.title), g) for g in groups]
            report["tabs"] = [{"tab": slug, "sources": sorted(g.sources),
                               "chambers": None if g.chambers is None else sorted(g.chambers)} for slug, g in tabs]

            def terminal(q: str) -> dict[str, list[str]]:
                return {slug: [h.debate.debate_id for h in
                               search(ix, embedder, q, filters=Filters(None, None, g.chambers, g.sources),
                                      settings=engine).debates] for slug, g in tabs}

            def fresh() -> None:
                record.kept = KeptRankings(lambda: int(record.settings()["search_kept_lists"]))

            page, ms = timed(lambda: results(QUESTIONS[0]))
            report["first_search"] = {"q": QUESTIONS[0], "ms": ms, "steps": steps_of(page)}
            say(f"   First search after start: {ms / 1000:.1f} s. {steps_of(page)}")
            report["warm"] = []
            for n, q in enumerate(QUESTIONS[1:4]):
                runs = {"site": [], "terminal": [], "steps": []}
                for turn in range(2):               # each way twice, taking turns at going first
                    order = ("site", "terminal") if (n + turn) % 2 == 0 else ("terminal", "site")
                    for way in order:
                        if way == "site":
                            fresh()
                            page, ms = timed(lambda: results(q))
                            runs["steps"].append(steps_of(page))
                        else:
                            _lists, ms = timed(lambda: terminal(q))
                        runs[way].append(ms)
                report["warm"].append({"q": q, **runs})
                say(f"   {q[:50]!r}: site {min(runs['site']) / 1000:.2f} s, Terminal's search() "
                    f"{min(runs['terminal']) / 1000:.2f} s (best of two each). {runs['steps'][-1]}")

            # ---- 2. same results ---------------------------------------------------------------
            say("2. The site's first results against search() ...")
            report["same_results"] = []
            for q in QUESTIONS:
                want = terminal(q)
                for slug, _group in tabs:
                    got = shown_debates(results(q, tab=slug, per=str(engine.results)))
                    same = got == want[slug]
                    differs = next((i for i, (a, b) in enumerate(zip(got, want[slug])) if a != b),
                                   min(len(got), len(want[slug])))
                    report["same_results"].append({"q": q, "tab": slug, "same": same, "site": len(got),
                                                   "terminal": len(want[slug]),
                                                   "first_difference": None if same else differs})
                    say(f"   {'same' if same else 'DIFFERENT'}  {slug:22s} {len(got):3d} results  {q[:60]!r}"
                        + ("" if same else f" (first difference at {differs + 1}; search() has {len(want[slug])})"))

            # ---- 3. keyword match --------------------------------------------------------------
            say("3. The keyword match against the joined query it replaced (milliseconds, second run of each) ...")
            report["keyword"] = []
            filters = [("no filter", IndexFilters())] + [(slug, IndexFilters(None, None, g.chambers, g.sources))
                                                         for slug, g in tabs]
            limit = engine.candidates
            for q in QUESTIONS:
                words = query_words(q)
                for name, flt in filters:
                    times = {"new": [], "old": []}
                    rows = {}
                    for turn in range(2):
                        for way in (("old", "new") if turn == 0 else ("new", "old")):
                            run = (lambda: ix.fts(words, flt, limit)) if way == "new" else (lambda: old_join(ix, words, flt, limit))
                            rows[way], ms = timed(run)
                            times[way].append(ms)
                    same = rows["new"] == rows["old"]
                    report["keyword"].append({"q": q, "filter": name, "same": same, "rows": len(rows["new"]),
                                              "new_ms": times["new"], "old_ms": times["old"]})
                    say(f"   {'same' if same else 'DIFFERENT'}  {name:22s} now {times['new'][1]:8.0f}  before {times['old'][1]:8.0f}"
                        f"  (first runs: {times['new'][0]:.0f}, {times['old'][0]:.0f})  {q[:40]!r}")

            # ---- 4. highlights -----------------------------------------------------------------
            report["links"] = _links_without_a_page(ix)
            say("4. Scanned passages whose link has no page number (from a sample of the whole index):")
            for row in report["links"]:
                say(f"   {row['source']}: {row['no_page']} of {row['sampled']} sampled")
            report["highlights"] = []
            if args.pages > 0:
                say(f"   Placing {args.pages} passages of the scanned bound Record on their pages (downloads from GovInfo) ...")
                years = [row[0] for row in ix.conn.execute(
                    "SELECT DISTINCT year FROM passages WHERE source = ? ORDER BY year", (SCANNED_RECORD,))]
                chosen = _spread(years, args.pages)
                pictured = {min(chosen, key=lambda y: abs(y - want)) for want in LOOK_AT} if chosen else set()
                for year in chosen:
                    report["highlights"].append(_place_one(ix, pane, year, out if year in pictured else None))
                    row = report["highlights"][-1]
                    say(f"   {year}  {row['result']:10s} {row['ms'] / 1000:5.1f} s  {row.get('citation', '')}"
                        + (f"  picture: {row['picture']}" if row.get("picture") else ""))
                tried = [row for row in report["highlights"] if row["result"] != "no passage"]
                paged = [row for row in tried if row["link_names_a_page"]]
                placed = sum(1 for row in tried if row["result"] == "placed")
                report["placed"] = f"{placed} of {len(tried)}"
                report["placed_where_the_link_names_a_page"] = (
                    f"{sum(1 for row in paged if row['result'] == 'placed')} of {len(paged)}")
                say(f"   Placed: {report['placed']}; of those whose link names a page: "
                    f"{report['placed_where_the_link_names_a_page']}")
        finally:
            ix.close()

    # ---- 5. nothing written -----------------------------------------------------------------------
    changed = sorted(str(p) for p in index.rglob("*") if p.stat().st_mtime > began)
    report["index_files_changed"] = changed
    say(f"5. Files of the index folder changed during the check: {len(changed)}" + "".join(f"\n   {p}" for p in changed[:20]))
    same = all(row["same"] for row in report["same_results"])
    keyword = all(row["same"] for row in report["keyword"])
    report["summary"] = {"same_results": same, "keyword_same": keyword, "index_untouched": not changed,
                         "placed": report.get("placed")}
    (out / "report.json").write_text(json.dumps(report, indent=1))
    say(f"Summary: results the same: {same}; keyword rows the same: {keyword}; index untouched: {not changed}; "
        f"placed: {report.get('placed', 'not tried')}. Report: {out / 'report.json'}")
    return 0 if same and keyword and not changed else 1


def _spread(years: list[int], count: int) -> list[int]:
    """`count` of the years, evenly spread from the first to the last."""
    if len(years) <= count:
        return years
    return sorted({years[round(i * (len(years) - 1) / (count - 1))] for i in range(count)}) if count > 1 else years[:1]


def _links_without_a_page(ix) -> list[dict]:
    """Of about 20,000 passages taken evenly from the whole index: per source, how many scanned
    ones there are and how many of their links name no page."""
    low, high = ix.conn.execute("SELECT min(id), max(id) FROM passages").fetchone()
    if low is None:
        return []
    step = max(1, (high - low) // 20000)
    counts: dict[str, list[int]] = {}
    ids = list(range(low, high + 1, step))
    for start in range(0, len(ids), 500):
        chunk = ids[start:start + 500]
        for source, link in ix.conn.execute(
                f"SELECT source, pdf_url FROM passages WHERE scanned = 1 AND id IN ({','.join('?' * len(chunk))})", chunk):
            pair = counts.setdefault(source, [0, 0])
            pair[0] += 1
            pair[1] += "#page=" not in link
    return [{"source": source, "sampled": n, "no_page": missing} for source, (n, missing) in sorted(counts.items())]


def _place_one(ix, pane, year: int, pictures: Path | None) -> dict:
    """Place the middle passage of the scanned bound Record's `year` on its page; with `pictures`,
    also save the page with the bands drawn, and the passage's text beside it."""
    count = ix.conn.execute("SELECT count(*) FROM passages WHERE source = ? AND year = ?",
                            (SCANNED_RECORD, year)).fetchone()[0]
    row = ix.conn.execute("SELECT passage_id FROM passages WHERE source = ? AND year = ? ORDER BY id LIMIT 1 OFFSET ?",
                          (SCANNED_RECORD, year, count // 2)).fetchone()
    if row is None:
        return {"year": year, "result": "no passage", "ms": 0.0}
    passage = ix.passage(row[0])
    answer, ms = timed(lambda: pane.answer(passage, "", ""))
    result = "placed" if answer["bands"] else {"scan": "unplaced", "text": "no page"}.get(answer["kind"], answer["kind"])
    found = {"year": year, "passage": passage.passage_id, "citation": passage.citation, "link": passage.pdf_url,
             "result": result, "note": answer["note"], "ms": ms, "bands": len(answer["bands"]),
             "page": answer["page"], "pages": answer["pages"], "words": len(passage.text.split()),
             "link_names_a_page": "#page=" in passage.pdf_url}
    if pictures is not None and answer["kind"] == "scan":
        try:
            name = pictures / f"page-{year}.png"
            save_picture(pane, passage, answer, name)
            name.with_suffix(".txt").write_text(f"{passage.citation}\n{passage.pdf_url}\n{result}: {answer['note'] or ''}\n\n"
                                                f"{passage.text}\n")
            found["picture"] = str(name)
        except Exception as exc:  # noqa: BLE001 (a picture that cannot be drawn does not end the check)
            found["picture_error"] = repr(exc)
    return found


def save_picture(pane, passage, answer: dict, name: Path) -> None:
    """The page the pane would show for this answer, with the passage's bands drawn as the site draws them."""
    from PIL import Image, ImageDraw

    data, _kind = pane.picture(passage, str(answer["page"]))
    sheet = Image.open(io.BytesIO(data)).convert("RGBA")
    over = Image.new("RGBA", sheet.size, (0, 0, 0, 0))
    draw = ImageDraw.Draw(over)
    for x0, y0, x1, y1 in answer["bands"]:
        draw.rectangle([x0 * sheet.width, y0 * sheet.height, x1 * sheet.width, y1 * sheet.height], fill=(255, 214, 0, 82))
    Image.alpha_composite(sheet, over).convert("RGB").save(name)


if __name__ == "__main__":
    raise SystemExit(main())
