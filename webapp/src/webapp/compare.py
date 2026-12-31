"""Compare settings: one search ranked under two sets of search settings, side by side.

The settings that decide a ranking (the match cutoff, the weight on meaning, the weight on the
best passage, the passages considered, the neighboring passages scored together and their weight) are read for a side A and a side B from the address.
Each list is ranked for this page only (never kept, never added to the past searches), and one
side can be saved as the site's settings."""
from __future__ import annotations

from urllib.parse import parse_qsl, urlencode

from fastapi import Request
from fastapi.responses import RedirectResponse

from crecsearch import search as search_mod
from crecsearch.index import IndexMissing
from crecsearch.search import MAX_RUN_LENGTH, SearchSettings, Timings

from . import db
from .search import (RecordSearch, _Helpers, _Problem, address, long_date, steps_line, tab_label, tab_slug)

# (name in the address, the site setting it stands for, how the page names it, least, most)
FIELDS = (
    ("cut", "search_match_threshold_pct", "match cutoff", 0, 100),
    ("mix", "search_meaning_pct", "weight on meaning", 0, 100),
    ("focus", "search_focus_pct", "weight on the best passage", 0, 100),
    ("cand", "search_candidates", "passages considered", 1, 10_000),
    ("run", "search_run_length", "number of neighboring passages", 1, MAX_RUN_LENGTH),
    ("runw", "search_run_weight_pct", "weight on neighboring passages", 0, 100),
)
LABELS = {"cut": "Match cutoff, percent of the best score", "mix": "Weight on meaning, percent (the rest is exact words)",
          "focus": "Weight on the best passage, percent (the rest is how much of the debate matches)",
          "cand": "Passages considered",
          "run": "Neighboring passages also scored together (1: each passage on its own)",
          "runw": "Weight on neighbors together, percent of the weight on meaning"}
LIMITS = {name: (low, high) for name, _setting, _label, low, high in FIELDS}
SIDES = ("a", "b")
B_CUTOFF = "90"   # what side B's cutoff starts at when its box is left blank
CARRIED = ("source", "from", "to", "chamber", "kind", "idx", "per")   # the search's own choices, kept as they are
TOP = 10
SAVED = "Saved. Searches now use side {side}'s settings."
NOT_SAVED = "Nothing was saved"


def read_sides(params, s: dict[str, str]) -> tuple[dict[str, dict[str, str]], _Problem | None]:
    """Each side's boxes as text ({"a": {"cut": "60", ...}, "b": ...}); a blank box is the
    site's own setting (and 90 for side B's cutoff). The first box that is not a whole number in
    range is the problem."""
    shown: dict[str, dict[str, str]] = {}
    problem = None
    for side in SIDES:
        shown[side] = {}
        for name, setting, label, low, high in FIELDS:
            text = (params.get(f"{side}_{name}") or "").strip()
            if not text:
                text = B_CUTOFF if (side, name) == ("b", "cut") else s[setting]
            elif not (text.isascii() and text.isdigit() and len(text) <= 6 and low <= int(text) <= high):
                problem = problem or _Problem(f"Side {side.upper()}: the {label} must be a whole number "
                                              f"from {low:,} to {high:,}.")
            shown[side][name] = text
    return shown, problem


def same_line(a: list[str], b: list[str], per: int) -> str | None:
    """"7 of the top 10 are the same, 18 of the top 25." for two lists of debate ids."""
    longest = max(len(a), len(b))
    if not longest:
        return None
    if longest == 1:
        return "The top result is the same." if a == b else "The top results differ."
    parts = [(len(set(a[:n]) & set(b[:n])), n) for n in sorted({min(TOP, per, longest), min(per, longest)})]
    return (f"{parts[0][0]} of the top {parts[0][1]} are the same"
            + "".join(f", {same} of the top {n}" for same, n in parts[1:]) + ".")


def _rows(hits, first_place: int, other_places: dict[str, int]) -> list[dict]:
    rows = []
    for place, hit in enumerate(hits, first_place):
        there = other_places.get(hit.debate.debate_id)
        best = hit.passages[0].passage if hit.passages else None
        rows.append({"place": place, "hit": hit, "date": long_date(hit.unit.date),
                     "citation": best.citation if best else "",
                     "where": f"also no. {there} in the other list" if there else "only in this list",
                     "kind": "only" if there is None else "same" if there == place else "moved"})
    return rows


def view(search: RecordSearch, params) -> tuple[dict, int]:
    """Everything the page shows, and its status."""
    s = search.settings()
    shown, problem = read_sides(params, s)
    status, missing, facts = 200, None, None
    out = {"q": "", "sides": [], "same": None, "tabs": [], "problem": None, "labels": LABELS,
           "limits": LIMITS,
           "carried": [(k, v) for k, v in params.multi_items() if k in CARRIED], "tab": params.get("tab", "")}
    try:
        ix, stamp = search.open()
    except IndexMissing:
        ix, missing = None, search.missing_text
    try:
        if ix is not None:
            try:
                facts = search.facts(ix, stamp)
            except IndexMissing:
                missing = search.missing_text
        ask = search.ask(params, s, facts)
        out["q"] = ask.q
        problem = problem or ask.problem
        fields = [{"side": side, "letter": side.upper(), "values": shown[side]} for side in SIDES]
        out["fields"] = fields
        if missing or problem or not ask.q:
            out["problem"] = missing or (problem.message if problem else None)
            return out, (problem.status if problem and not missing else 200)
        groups = search.groups(ask, s, facts)
        slugs = [tab_slug(g.title) for g in groups]
        if not groups:
            return out, 200
        group = groups[slugs.index(ask.tab)] if ask.tab in slugs else groups[0]
        out["tab"] = tab_slug(group.title)
        if len(groups) > 1:
            out["tabs"] = [{"label": tab_label(g.title), "selected": g is group,
                            "href": address("/record/compare", params, tab=tab_slug(g.title), saved=None)}
                           for g in groups]
        keep = max(int(s["search_keep"]), ask.per)
        jobs = []
        for side in SIDES:
            v = {name: int(shown[side][name]) for name, *_rest in FIELDS}
            jobs.append((side, SearchSettings(meaning_pct=v["mix"], candidates=v["cand"], results=ask.per,
                                              focus_pct=v["focus"], threshold_pct=v["cut"], run_length=v["run"],
                                              run_weight_pct=v["runw"]),
                         search.filters(ask, group)))
        try:
            ranked = search.rank_each(ix, ask.q, jobs, keep=keep, embed_on_each=True, present=facts.chambers)
            opened = {side: search_mod.open_page(ix, ranked[side], 0, ask.per) for side in SIDES}
        except IndexMissing:
            out["problem"] = search.missing_text
            return out, 200
        except _Problem as exc:
            out["problem"] = exc.message
            return out, exc.status
    finally:
        if ix is not None:
            ix.close()
    places = {side: {rd.debate_id: n for n, rd in enumerate(ranked[side].debates, 1)} for side in SIDES}
    ids = {side: [hit.debate.debate_id for hit in opened[side][0]] for side in SIDES}
    out["same"] = same_line(ids["a"], ids["b"], ask.per)
    for side, other in (("a", "b"), ("b", "a")):
        hits, open_ms = opened[side]
        mix = int(shown[side]["mix"])
        out["sides"].append({
            "side": side, "letter": side.upper(), "values": shown[side],
            "rows": _rows(hits, 1, places[other]),
            "steps": steps_line(Timings(open=open_ms).plus(ranked[side].timings), mix),
            "matched": f"{ranked[side].found:,} matched",
            "back": urlencode([(k, v) for k, v in params.multi_items() if k != "saved"]),
        })
    return out, status


def add_routes(app, *, site, render, require_csrf, search: RecordSearch, validate) -> None:
    @app.get("/record/compare")
    def compare_page(request: Request):
        context, status = view(search, request.query_params)
        saved = request.query_params.get("saved")
        context["saved"] = SAVED.format(side=saved.upper()) if saved in SIDES else None
        context["helpers"] = _Helpers
        return render(request, "record_compare.html", context, status)

    @app.post("/record/compare/save")
    async def compare_save(request: Request):
        form = await request.form()
        text = lambda name: form.get(name) if isinstance(form.get(name), str) else ""   # noqa: E731
        require_csrf(request, text("csrf"))
        side = text("side")
        values, errors = validate({setting: text(name) for name, setting, *_rest in FIELDS},
                                  names={setting for _name, setting, *_rest in FIELDS})
        if side not in SIDES:
            errors = ["Choose side A or side B."]
        if errors:
            return render(request, "record_base.html", {"error": f"{NOT_SAVED}: " + " ".join(errors)}, 400)
        conn = site.connect()
        try:
            changed = [n for n, v in values.items() if db.get_setting(conn, n) != v]
            conn.execute("BEGIN")
            for name, value in values.items():
                db.set_setting(conn, name, value)
            if changed:
                now = site.now()
                db.audit(conn, f"settings changed by {request.state.user}: {', '.join(changed)}",
                         at=now.timestamp() if hasattr(now, "timestamp") else float(now))
            conn.execute("COMMIT")
        except BaseException:
            if conn.in_transaction:
                conn.execute("ROLLBACK")
            raise
        finally:
            conn.close()
        allowed = {"q", "tab", *CARRIED, *(f"{s}_{name}" for s in SIDES for name, *_rest in FIELDS)}
        back = [(k, v) for k, v in parse_qsl(text("back"), keep_blank_values=True) if k in allowed]
        return RedirectResponse("/record/compare?" + urlencode([*back, ("saved", side)]), status_code=303)
