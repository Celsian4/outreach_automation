# Text corrections: implementation plan

> **For agentic workers:** implemented inline with superpowers:executing-plans; one fresh reviewer at the end.

**Goal:** approved users correct misread passages; the index follows.

**Architecture:** `crecsearch.corrections` keeps the record and brings an index in line with it;
`Index.set_texts` is the one place a stored passage's text and vector change; `webapp.corrections`
adds the routes, the permission check and a retry thread.

**Spec:** docs/superpowers/specs/2026-12-29-ocr-corrections-design.md

## Global constraints

- Failing test first. All three suites stay green. Search logic stays in `crecsearch`.
- Nothing is written under the index folder except through `Index.set_texts` (and the RUNNING mark).

## Review focus

- A rebuild that changed a passage's text: never overwritten, listed.
- The same words twice in a passage, or an edit across the shared edge: neighbour never garbled.
- Two saves at once from the same starting text: one wins, the other is told.
- An index run holding the lock: saved, waiting, applied later.
- A crash between vector and text: the next pass finishes it.

### Task 1: `Index.set_texts(changes: Sequence[tuple[str, str]], vectors: np.ndarray) -> None`
Files: `crecsearch/src/crecsearch/index.py`, `table.py`; tests `crecsearch/tests/test_set_texts.py`.
- [ ] Tests: keyword search finds new words and not old; vector row replaced and others untouched;
  a pending vector is replaced; unknown id raises KeyError and nothing changes; wrong width raises;
  read-only raises ReadOnlyIndex; the in-memory table is carried over, not read again.
- [ ] Vectors first (atomic file replace), then text and keyword rows in one transaction.

### Task 2: `crecsearch.corrections`
Tests `crecsearch/tests/test_corrections.py`.
- `carry_edit(old, new, neighbour, before: bool) -> str | None`
- `Store(path)`: `save(who, at, passage_id, source, citation, changes) -> int`, `undo(id, who, at)`,
  `current(ids) -> dict[str, Current]`, `listing(limit, offset)`, `wanted() -> dict[id, Wanted]`
- `correct(store, index, passage_id, base, text, who, at)`; `bring_in_line(store, home, embedder) -> Outcome`

### Task 3: permission: `users.can_correct`, `auth.may_correct`, `auth.set_correct`, CLI `set-correct`, `list-users`
### Task 4: website: `webapp/corrections.py` routes, pane facts, labels, Corrections page, setting
### Task 5: `record.js` editor, CSS; checked in a headless browser
### Task 6: docs, whole suite, independent review, timing on a large index
