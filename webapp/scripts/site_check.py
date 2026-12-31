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

It also reads the passage table (each passage's debate, source, year and chamber, held in memory)
and compares it with the rows of the index itself: a sample of them, or every one with
`--table-rows all`. With `--before FOLDER`, a copy of this repository as it was before a change,
it runs the first questions through that code's `search()` as well, with the same query vectors,
and reports whether the results are the same and how long each took.

A shorter run: `--questions 3 --join-runs 1 --pages 0`.
"""
from __future__ import annotations

import argparse
import io
import json
import os
import re
import secrets
import subprocess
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
    parser.add_argument("--questions", type=int, default=len(QUESTIONS), help="how many of the questions to ask")
    parser.add_argument("--join-runs", type=int, default=2, help="times the old joined keyword query is run for "
                        "each question and filter (it is the slow one; 0 leaves the comparison out)")
    parser.add_argument("--table-rows", default="50000", help="rows of the index the passage table is compared "
                        "with: a number (spread over the index) or 'all'")
    parser.add_argument("--before", help="a copy of the repository before a change: the questions are also run "
                        "through its search(), to compare results and times")
    args = parser.parse_args(argv)
    questions = QUESTIONS[:max(1, args.questions)]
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
    report: dict = {"index": str(index), "code": str(Path(__file__).resolve().parents[2]), "questions": questions}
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
                                threshold_pct=int(settings["search_match_threshold_pct"]),
                                run_length=int(settings["search_run_length"]),
                                run_weight_pct=int(settings["search_run_weight_pct"]))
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

            say("   The passage table (each passage's debate, source, year and chamber, held in memory):")
            report["table"] = _check_table(ix, args.table_rows, say)

            page, ms = timed(lambda: results(questions[0]))
            report["first_search"] = {"q": questions[0], "ms": ms, "steps": steps_of(page)}
            say(f"   First search after start: {ms / 1000:.1f} s. {steps_of(page)}")
            report["warm"] = []
            for n, q in enumerate(questions[1:4]):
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
            for q in questions:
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

            # ---- 2b. the code as it was before -------------------------------------------------
            if args.before:
                report["before"] = _against_before(Path(args.before).expanduser().resolve(), out, index, questions,
                                                   report["tabs"], engine, embedder, ix, search, Filters, say)

            # ---- 3. keyword match --------------------------------------------------------------
            say("3. The keyword match against the joined query it replaced (milliseconds, last run of each) ...")
            report["keyword"] = []
            filters = [("no filter", IndexFilters())] + [(slug, IndexFilters(None, None, g.chambers, g.sources))
                                                         for slug, g in tabs]
            limit = engine.candidates
            for q in questions:
                words = query_words(q)
                for name, flt in filters:
                    times = {"new": [], "old": []}
                    rows = {}
                    for turn in range(max(2, args.join_runs)):
                        for way in (("old", "new") if turn % 2 == 0 else ("new", "old")):
                            if way == "old" and turn >= args.join_runs:
                                continue
                            run = (lambda: ix.fts(words, flt, limit)) if way == "new" else (lambda: old_join(ix, words, flt, limit))
                            rows[way], ms = timed(run)
                            times[way].append(ms)
                    same = rows["new"] == rows["old"] if "old" in rows else None
                    report["keyword"].append({"q": q, "filter": name, "same": same, "rows": len(rows["new"]),
                                              "new_ms": times["new"], "old_ms": times["old"]})
                    before = f"before {times['old'][-1]:8.0f}" if times["old"] else "before  not run"
                    say(f"   {'not compared' if same is None else 'same' if same else 'DIFFERENT'}  {name:22s} "
                        f"now {times['new'][-1]:8.0f}  {before}  (first run now: {times['new'][0]:.0f})  {q[:40]!r}")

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
    keyword = all(row["same"] is not False for row in report["keyword"])
    table = report["table"]["same"]
    before = report.get("before", {}).get("same")
    report["summary"] = {"same_results": same, "keyword_same": keyword, "table_same": table, "same_as_before": before,
                         "index_untouched": not changed, "placed": report.get("placed")}
    (out / "report.json").write_text(json.dumps(report, indent=1))
    say(f"Summary: results the same: {same}; keyword rows the same: {keyword}; passage table the same as the index: {table}; "
        f"same as the code before: {'not run' if before is None else before}; index untouched: {not changed}; "
        f"placed: {report.get('placed', 'not tried')}. Report: {out / 'report.json'}")
    return 0 if same and keyword and table and before is not False and not changed else 1


def _check_table(ix, rows: str, say) -> dict:
    """Read the passage table afresh (timed), then compare it with the index's own rows: every row
    (`rows` = 'all') or about `rows` of them spread over the index, and the passage counts of up
    to 2,000 of their debates."""
    from crecsearch import table as table_mod

    table_mod._tables.clear()
    table, read_ms = timed(ix.table)
    count = ix.conn.execute("SELECT count(*) FROM passages").fetchone()[0]
    say(f"   read in {read_ms / 1000:.1f} s: {len(table.ids):,} passages (the index counts {count:,})")
    columns = "SELECT id, source, year, chamber, debate_id FROM passages"

    def batches():
        if rows == "all":
            cursor = ix.conn.execute(columns)
            while found := cursor.fetchmany(50_000):
                yield None, found
            return
        low, high = ix.conn.execute("SELECT min(id), max(id) FROM passages").fetchone()
        if low is None:
            return
        wanted = list(range(low, high + 1, max(1, (high - low) // max(1, int(rows)))))
        for start in range(0, len(wanted), 500):
            part = wanted[start:start + 500]
            yield part, ix.conn.execute(f"{columns} WHERE id IN ({','.join('?' * len(part))})", part).fetchall()

    compared = differ = 0
    examples: list[dict] = []
    debates: dict[str, int] = {}
    started = time.perf_counter()
    for asked, found in batches():
        ids = [row[0] for row in found]
        meta, facts = table.meta(ids), table.facts(ids)
        for rowid, source, year, chamber, debate_id in found:
            compared += 1
            if meta.get(rowid) != (source, year, chamber) or facts.get(rowid) != (debate_id, chamber):
                differ += 1
                if len(examples) < 5:
                    examples.append({"rowid": rowid, "index": [source, year, chamber, debate_id],
                                     "table": [meta.get(rowid), facts.get(rowid)]})
            if len(debates) < 2000:
                debates.setdefault(debate_id, rowid)
        if asked is not None:            # a rowid the index does not hold must not be in the table either
            extra = table.meta(set(asked) - set(ids))
            differ += len(extra)
            examples += [{"rowid": rowid, "index": None, "table": list(value)} for rowid, value in list(extra.items())[:5 - len(examples)]]
    totals_same = table.totals(list(debates.values())) == ix.debate_totals(list(debates))
    same = differ == 0 and len(table.ids) == count and totals_same
    say(f"   {compared:,} passages compared with their rows in the index ({time.perf_counter() - started:.0f} s): "
        f"{differ} differ; passage counts of {len(debates):,} debates: {'same' if totals_same else 'DIFFERENT'}")
    for example in examples:
        say(f"      {example}")
    return {"read_ms": read_ms, "passages": len(table.ids), "index_count": count, "compared": compared, "differ": differ,
            "examples": examples, "debates_compared": len(debates), "totals_same": totals_same, "same": same}


_BEFORE_DRIVER = '''"""Runs searches through the crecsearch on this process's path; written by site_check.py."""
import json
import sys
import time

import numpy as np

import crecsearch
from crecsearch.index import Index
from crecsearch.search import Filters, SearchSettings, search

job = json.load(open(sys.argv[1]))


class Given:
    """Answers with the vectors the checking process got from the model."""

    def query(self, text):
        return np.array(job["vectors"][text], dtype=np.float32)


out = {"code": crecsearch.__file__, "runs": []}
ix = Index(job["index"], readonly=True)
try:
    for q in job["questions"]:
        for tab in job["tabs"]:
            flt = Filters(None, None, None if tab["chambers"] is None else set(tab["chambers"]), set(tab["sources"]))
            started = time.perf_counter()
            result = search(ix, Given(), q, filters=flt, settings=SearchSettings(**job["settings"]))
            ms = (time.perf_counter() - started) * 1000
            out["runs"].append({"q": q, "tab": tab["tab"], "ms": round(ms, 1),
                                "shown": [[h.debate.debate_id, h.score, h.matched, h.total,
                                           [[p.passage.passage_id, p.score] for p in h.passages]] for h in result.debates]})
            print(f"      before: {ms / 1000:6.1f} s  {tab['tab']:22s} {q[:50]!r}", flush=True)
finally:
    ix.close()
json.dump(out, open(sys.argv[2], "w"))
'''


def _against_before(before: Path, out: Path, index: Path, questions, tabs, engine, embedder, ix, search, Filters, say) -> dict:
    """Run the questions through `search()` of the repository copy at `before` (a child process
    with that copy's crecsearch on its path, given the vectors this process's model made) and
    through this code's, and compare what each returns and how long it takes."""
    import numpy as np
    from dataclasses import asdict, replace

    # neighbours together is newer than the code before: both sides search without it
    engine = replace(engine, run_length=1)
    engine_for_before = {k: v for k, v in asdict(engine).items() if not k.startswith("run_")}
    source = before / "crecsearch" / "src"
    say(f"2b. The same searches through the code in {before} ...")
    if not (source / "crecsearch" / "search.py").exists():
        say(f"   no crecsearch at {source}: left out")
        return {"same": None, "error": f"no crecsearch at {source}"}
    vectors = {q: np.asarray(embedder.query(q), dtype=np.float32).tolist() for q in questions}
    job, answer, driver = out / "before-job.json", out / "before-answer.json", out / "before_driver.py"
    job.write_text(json.dumps({"index": str(index), "questions": list(questions), "tabs": tabs,
                               "settings": engine_for_before, "vectors": vectors}))
    driver.write_text(_BEFORE_DRIVER)
    answer.unlink(missing_ok=True)
    done = subprocess.run([sys.executable, str(driver), str(job), str(answer)], env={**os.environ, "PYTHONPATH": str(source)})
    if done.returncode != 0 or not answer.exists():
        say(f"   the code before did not finish (exit {done.returncode}): left out")
        return {"same": None, "error": f"exit {done.returncode}"}
    old = json.loads(answer.read_text())
    if before not in Path(old["code"]).resolve().parents:
        say(f"   the child ran {old['code']}, not the copy in {before}: left out")
        return {"same": None, "error": f"ran {old['code']}"}

    class Given:
        def query(self, text):
            return np.array(vectors[text], dtype=np.float32)

    runs = []
    for run in old["runs"]:
        tab = next(t for t in tabs if t["tab"] == run["tab"])
        flt = Filters(None, None, None if tab["chambers"] is None else set(tab["chambers"]), set(tab["sources"]))
        result, ms = timed(lambda: search(ix, Given(), run["q"], filters=flt, settings=engine))
        shown = json.loads(json.dumps([[h.debate.debate_id, h.score, h.matched, h.total,
                                        [[p.passage.passage_id, p.score] for p in h.passages]] for h in result.debates]))
        same = shown == run["shown"]
        runs.append({"q": run["q"], "tab": run["tab"], "same": same, "results": len(shown), "before_ms": run["ms"], "now_ms": ms})
        say(f"   {'same' if same else 'DIFFERENT'}  {run['tab']:22s} {len(shown):3d} results  before {run['ms'] / 1000:6.1f} s  "
            f"now {ms / 1000:6.1f} s  {run['q'][:50]!r}")
    return {"code": old["code"], "same": all(run["same"] for run in runs), "runs": runs}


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
            pair[1] += "#page=" not in link and "/page/n" not in link   # a PDF page, or an Internet Archive leaf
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
