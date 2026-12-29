# Templatemerge Website Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** A private, login-protected website where Carter uploads a templatemerge workbook, templates and attachments, runs Check and Build, and downloads a zip of unsent .msg files, with no Outlook on the server.

**Architecture:** The engine (`templatemerge`) gains a path-resolver hook, an output-folder override, a progress callback and a second adapter, `msgfile.FileAdapter`, that reads .oft/.msg with extract-msg and writes .msg with msgforge. A new `webapp` package (FastAPI, server-rendered Jinja pages, SQLite for accounts/sessions/settings) stores each batch in its own folder, matches the workbook's paths to uploads, runs the engine in a background thread and zips the result. Docker Compose runs the app behind Caddy on an OVH VPS.

**Tech Stack:** Python 3.10+, openpyxl, extract-msg, msgforge, FastAPI, Jinja2, uvicorn, python-multipart, argon2-cffi, pyotp, sqlite3 (stdlib), pytest + httpx (FastAPI TestClient), Docker Compose, Caddy.

**Spec:** `docs/superpowers/specs/2026-12-03-webapp-design.md` (repository copy of the approved Claude Doc https://claude.ai/artifact/UrBvVYo9j1x8e2ENoAvx4f). Binding background: `docs/superpowers/specs/2026-11-30-templatemerge-design.md`, `docs/build-decisions.md`.

## Global Constraints

- Python `>=3.10`; tests run on Linux and macOS without Outlook.
- Never send email, never write to anyone's Outlook or Drafts, never modify an uploaded file (uploads are read, copied into zips, never rewritten).
- Only `templatemerge/outlook.py` imports pywin32; only `templatemerge/msgfile.py` imports `extract_msg` / `msgforge`.
- `webapp` contains no merge rules: it calls `run_check` / `run_build` and formats their `Report`.
- Existing CLI behavior and all existing tests stay unchanged (new parameters default to today's behavior).
- Failing test first for every piece; `python -m pytest -q` green after every task; record rulings in `docs/build-decisions.md` in the existing "Task N: Ruling: ... — cost if wrong: ..." style.
- Every site default is a site setting (Settings page), not a constant buried in code: batch retention `24` hours, address cache `7` days, session length `12` hours, lockout `5` failures / `15` minutes, upload limits `50` MB per file / `200` MB per batch.
- Dependencies: add extra `files = ["extract-msg>=0.58", "msgforge>=1.0"]` and extra `web = ["fastapi", "jinja2", "uvicorn[standard]", "python-multipart", "argon2-cffi", "pyotp", "templatemerge[files]"]`; `dev` gains `httpx` and `templatemerge[web]`. Pin exact versions in `deploy/requirements.lock`.
- Copy for missing files: the engine's existing message plus ` (upload it on the batch page)`.
- Report note when the site ignores the workbook's output folder, exact text: `Output folder is ignored on the website; download the zip instead.`
- Output files: both .oft and .msg are first-class; by default each email is saved in its template's format (`Output format = same as template`). The .oft warning below shows only until the manual Outlook check passes for .oft.
- .oft warning, exact text: `.oft files made on the website haven't been checked in Outlook yet; open one in classic Outlook before sending the batch.`

## Review Focus

1. A zip whose entries are named `../x`, absolute (`/etc/x`, `C:\x`), symlinks, or expand past the batch limit: rejected with a message, nothing written outside the batch folder (Task 6).
2. A template whose body is RTF-only, or that carries an attached email (embedded .msg) or a reference-only attachment: a clear batch error naming the file, never a crash or a silently dropped attachment (Tasks 3, 4).
3. Workbook paths written as Windows absolute paths, with different letter case, or with the same file name in two uploaded folders: matched as the spec says, or one ambiguity error naming both (Task 6).
4. Non-ASCII subjects, names and file names (é, ü, 日本, emoji): preserved in the .msg and in zip entry names (Tasks 4, 7).
5. Someone signed in as user B requests user A's batch id, zip or job status: 404, identical to a missing batch (Task 8).

---

### Task 1: Pluggable path resolver in the engine

**Files:**
- Modify: `templatemerge/model.py` (`Batch`), `templatemerge/workbook.py` (`_resolve`, `read_workbook`), `templatemerge/rowplan.py:24,165`, `templatemerge/build.py:88-91`
- Create: `templatemerge/references.py`
- Test: `tests/test_workbook.py`, `tests/test_build.py`, `tests/test_references.py`

**Interfaces:**
- Produces: `Resolver = Callable[[Path, str], Path]` in `model.py`; `Batch.resolve: Resolver` (last field, `field(default=resolve_path, compare=False, repr=False)`); `workbook.resolve_path(folder: Path, text: str) -> Path` (today's `_resolve`, renamed; keep `_resolve = resolve_path` alias); `read_workbook(path: Path, resolve: Resolver = resolve_path) -> Batch`; `run_check(workbook, adapter, *, resolve: Resolver = resolve_path)`; `references.file_references(workbook: Path) -> list[FileRef]` with `FileRef(text: str, where: str, row: int | None)` frozen dataclass; `where` is one of `"Template setting"`, `"Attachments tab"`, `"Template column"`, `"Attachments column"`.

- [ ] **Step 1: Write the failing tests**

```python
def test_custom_resolver_is_used_everywhere(tmp_path):
    seen = []
    def resolve(folder, text):
        seen.append(text)
        return tmp_path / "up" / PureWindowsPath(text).name
    wb = make_wb(tmp_path, files=["C:\\docs\\a.pdf"], headers=("To", "Template", "Attachments"),
                 rows=[("x@y.com", "Other\\r.oft", "+b.pdf")])
    report = run_check(wb, FakeOutlook({}), resolve=resolve)
    assert {"t.oft", "C:\\docs\\a.pdf", "Other\\r.oft"} <= set(seen)

def test_file_references_lists_every_named_file(tmp_path):
    wb = make_wb(tmp_path, files=["a.pdf"], headers=("To", "Template", "Attachments"),
                 rows=[("x@y.com", "r.oft", "+b.pdf; c.pdf"), ("z@y.com", "", "(none)")])
    refs = file_references(wb)
    assert [(r.text, r.where, r.row) for r in refs] == [
        ("t.oft", "Template setting", None), ("a.pdf", "Attachments tab", None),
        ("r.oft", "Template column", 2), ("b.pdf", "Attachments column", 2), ("c.pdf", "Attachments column", 2)]
```
Also: `test_file_references_raises_workbook_error_for_bad_workbook` (no Settings tab → `WorkbookError`).

- [ ] **Step 2: Run them to verify they fail** — `python -m pytest tests/test_build.py::test_custom_resolver_is_used_everywhere tests/test_references.py -q` → FAIL (unexpected keyword `resolve`; no module `references`).

- [ ] **Step 3: Implement.** Thread `resolve` from `run_check`/`run_build` → `_prepare` → `read_workbook`, store on `Batch`; `rowplan.plan_row` and `build._row_template` call `batch.resolve(folder, text)`. `file_references` reads the workbook with a recording resolver, then each row's `template` cell and `attachments` cell (strip a leading `+`, skip blank and `(none)`, `overrides.split_list`). The Output folder setting is not a file reference.

- [ ] **Step 4: Run the full suite** — `python -m pytest -q` → all pass (existing 164 + new).

- [ ] **Step 5: Commit** — `git commit -m "feat(engine): pluggable path resolver and file_references"`

### Task 2: Output format "same as template", output-folder override, progress callback

Carter (2026-12-03): both .oft and .msg must be savable, and generally an email is saved in the same format as the template it came from, so no format conversion is needed for now.

**Files:**
- Modify: `templatemerge/model.py` (`OutputFormat`), `templatemerge/workbook.py` (`_read_settings`, starter Settings tab notes), `templatemerge/build.py` (`run_build`, `Report`)
- Test: `tests/test_workbook.py`, `tests/test_build.py`

**Interfaces:**
- Consumes: Task 1 `resolve` parameter.
- Produces: `OutputFormat = Literal["same as template", "oft", "msg"]`; the `Output format` setting accepts `same as template` (new default; a blank setting means it), `oft` or `msg`. With `same as template`, each email takes its own row template's extension (`.oft` → `oft`, `.msg` → `msg`, compared case-insensitively), so a batch with mixed templates produces mixed files. `oft`/`msg` still force one format for the whole batch (CLI and website alike). `run_build(workbook, adapter, now=None, *, resolve=resolve_path, out_root: Path | None = None, progress: Callable[[int, int], None] | None = None) -> Report`. With `out_root`, the dated folder is created under `out_root` instead of `settings.output_folder`. `progress(done, total)` is called once with `(0, len(plans))` before the first email and after each email (built or failed).

Extra tests for this task: `test_output_format_defaults_to_same_as_template` (blank setting → `"same as template"`), `test_same_as_template_follows_each_rows_template` (Settings template `t.oft`, a row with Template `r.msg` → files `a@x.com.oft` and `b@x.com.msg`, and `FakeOutlook.calls` fmt `"oft"` / `"msg"`), `test_explicit_msg_overrides_oft_templates`, `test_bad_output_format_message_lists_three_choices`. Record a Ruling in `docs/build-decisions.md`: the default changes from `oft` to `same as template` at Carter's request; workbooks that set `oft` or `msg` explicitly behave exactly as before.

- [ ] **Step 1: Write the failing tests**

```python
def test_out_root_replaces_output_folder(tmp_path):
    wb = make_wb(tmp_path, rows=[("a@x.com",)])
    report = run_build(wb, fake_for(tmp_path), now=NOW, out_root=tmp_path / "site")
    assert report.folder.parent == tmp_path / "site"
    assert not (tmp_path / "Out").exists()

def test_progress_reports_every_email(tmp_path):
    calls = []
    wb = make_wb(tmp_path, rows=[("a@x.com",), ("b@x.com",)])
    run_build(wb, fake_for(tmp_path), now=NOW, progress=lambda d, t: calls.append((d, t)))
    assert calls == [(0, 2), (1, 2), (2, 2)]
```
(`fake_for` / `NOW`: reuse whatever `tests/test_build.py` already uses to make a `FakeOutlook` with `t.oft`.)

- [ ] **Step 2: Verify fail** — `python -m pytest tests/test_build.py -k "out_root or progress" -q` → FAIL.
- [ ] **Step 3: Implement** in `run_build`.
- [ ] **Step 4: Full suite** — `python -m pytest -q` → pass.
- [ ] **Step 5: Commit** — `feat(engine): run_build output override and progress callback`

### Task 3: FileAdapter.read_template (no Outlook)

**Files:**
- Create: `templatemerge/msgfile.py`, `tests/msgfactory.py` (test helper that writes template files with msgforge)
- Modify: `pyproject.toml` (extras `files`, `web`, `dev`)
- Test: `tests/test_msgfile.py`

**Interfaces:**
- Produces: `class FileAdapter` implementing `build.OutlookAdapter`; `FileAdapter.read_template(path: Path) -> TemplateInfo`; `class TemplateFileError(RuntimeError)`. `tests/msgfactory.make_template(path, *, subject="", html="", to=(), cc=(), bcc=(), attachments=(), inline=()) -> Path` where `attachments` is `[(name, bytes)]` and `inline` is `[(name, bytes, content_id)]`.

Facts checked on 2026-12-03 with extract-msg 0.58.3 / msgforge 1.0.0: `extract_msg.openMsg(path)` returns a message with `.subject`, `.htmlBody` (bytes, de-encapsulated from RTF when needed), `.recipients` (each `.email`, `.type` 1/2/3 = To/CC/BCC), `.attachments` (each `.longFilename`, `.cid`, `.hidden`, `.data`); a msgforge file round-trips all of these.

- [ ] **Step 1: Write the failing tests**

```python
def test_reads_subject_html_recipients(tmp_path):
    p = make_template(tmp_path / "t.oft", subject="Hi {Name}", html="<p>Hello {Name}</p>",
                      to=["a@x.com"], cc=["b@y.org"])
    info = FileAdapter().read_template(p)
    assert (info.subject, info.is_html, info.to, info.cc, info.bcc) == ("Hi {Name}", True, ["a@x.com"], ["b@y.org"], [])
    assert "Hello {Name}" in info.html

def test_inline_images_are_not_attachments(tmp_path):
    p = make_template(tmp_path / "t.msg", html='<p><img src="cid:logo1"></p>',
                      attachments=[("Brochure.pdf", b"%PDF")], inline=[("logo.png", b"PNG", "logo1")])
    assert FileAdapter().read_template(p).attachment_names == ["Brochure.pdf"]

def test_plain_text_template_is_not_html(tmp_path): ...       # html="" → is_html False
def test_unreadable_file_raises_template_file_error(tmp_path): ...  # random bytes → TemplateFileError naming the file
def test_embedded_email_attachment_is_an_error(tmp_path): ...  # Review Focus 2: attachment whose data isn't bytes → TemplateFileError "contains an attached email"
```
Recipient address rule: use the SMTP address property (`0x39FE`) when present, else `.email` if it contains `@`, else the display name (mirrors `outlook._smtp_address`).

- [ ] **Step 2: Verify fail** — `python -m pytest tests/test_msgfile.py -q` → FAIL (no module).
- [ ] **Step 3: Implement** `read_template` in `msgfile.py` (import `extract_msg` inside the method so the module imports without it). Inline = hidden, or its cid referenced as `cid:<id>` in the HTML (same rule as `outlook._is_inline`).
- [ ] **Step 4: Run** — `python -m pytest tests/test_msgfile.py -q` → pass; full suite green.
- [ ] **Step 5: Commit** — `feat(msgfile): read .oft/.msg templates without Outlook`

### Task 4: FileAdapter.build

**Files:**
- Modify: `templatemerge/msgfile.py`
- Test: `tests/test_msgfile.py`

**Interfaces:**
- Consumes: `RowPlan` (`model.py`), Task 3 helpers.
- Produces: `FileAdapter.build(plan: RowPlan, out_path: Path, fmt: str, drop_template_attachments: bool) -> list[str]` — returns the names of template regular attachments it left out (same contract as `ClassicOutlook.build`). Constants `MSG_CLSID`, `OFT_CLSID = "0006F046-0000-0000-C000-000000000046"`.

- [ ] **Step 1: Write the failing tests** (each builds then reads back with `FileAdapter().read_template` or `extract_msg.openMsg`)

```python
def test_build_round_trip(tmp_path):
    tpl = make_template(tmp_path / "t.msg", html='<p>x<img src="cid:logo1"></p>',
                        attachments=[("Old.pdf", b"%PDF")], inline=[("logo.png", b"PNG", "logo1")])
    (tmp_path / "new.pdf").write_bytes(b"%PDF2")
    plan = make_plan(template=tpl, to=["a@x.com"], cc=["c@x.com"], bcc=[], subject="Hé 日本",
                     html='<p>Hi Ann<img src="cid:logo1"></p>', attachments=[tmp_path / "new.pdf"])
    out = tmp_path / "Ann.msg"
    removed = FileAdapter().build(plan, out, "msg", drop_template_attachments=False)
    m = extract_msg.openMsg(str(out))
    assert removed == []
    assert m.subject == "Hé 日本"
    assert [(r.email, int(r.type)) for r in m.recipients] == [("a@x.com", 1), ("c@x.com", 2)]
    assert sorted(a.longFilename for a in m.attachments) == ["Old.pdf", "logo.png", "new.pdf"]
    assert m.getPropertyVal("0E070003") & 0x08  # MSGFLAG_UNSENT: opens as a draft

def test_drop_returns_removed_names_and_keeps_inline(tmp_path): ...   # drop=True → ["Old.pdf"]; logo.png still present, hidden, cid logo1
def test_oft_output_has_template_clsid_and_still_reads(tmp_path): ... # root CLSID == OFT_CLSID; read_template works on it
def test_template_file_is_not_modified(tmp_path): ...               # template bytes identical before/after build
```
(`make_plan`: small helper in the test building a `RowPlan` with defaults.)

- [ ] **Step 2: Verify fail** — `python -m pytest tests/test_msgfile.py -k build -q` → FAIL.
- [ ] **Step 3: Implement.** Re-read the template with extract-msg; `msgforge.Message(subject, html_body=plan.html, to, cc, bcc, sent=False)`; re-attach the template's inline images with their content ids via `attach_bytes`; keep or drop regular template attachments; `attach` each `plan.attachments` path. For `fmt == "oft"`, write the msgforge bytes with the root directory entry's CLSID replaced by `OFT_CLSID` (the root entry's CLSID sits at bytes 80–96 of the first directory entry; find the directory start from the CFB header field at offset 48). Record this as a Ruling in `docs/build-decisions.md`.
- [ ] **Step 4: Run** — `python -m pytest -q` → pass.
- [ ] **Step 5: Commit** — `feat(msgfile): write unsent .msg/.oft emails without Outlook`

### Task 5: Accounts, sessions, TOTP, CSRF, site settings

**Files:**
- Create: `webapp/__init__.py`, `webapp/db.py`, `webapp/auth.py`, `webapp/cli.py`
- Test: `tests/webapp/test_auth.py`, `tests/webapp/test_cli.py`

**Interfaces:**
- Produces:
  - `db.connect(path: Path) -> sqlite3.Connection` (creates tables `users`, `sessions`, `settings`, `audit`).
  - `db.get_setting(conn, name) -> str` / `db.set_setting(conn, name, value)`; `db.DEFAULTS = {"batch_hours": "24", "session_hours": "12", "lockout_failures": "5", "lockout_minutes": "15", "max_file_mb": "50", "max_batch_mb": "200", "helo_name": ""}`.
  - `auth.add_user(conn, username, password, *, totp=True) -> str | None` (returns the otpauth URI when TOTP is on); `auth.verify_login(conn, username, password, code, *, now) -> str` (returns a new session token, raises `LoginFailed(reason)`); `auth.user_for_session(conn, token, *, now) -> str | None`; `auth.logout(conn, token)`; `auth.csrf_token(session_token) -> str` and `auth.check_csrf(session_token, value) -> bool` (HMAC with the server secret).
  - CLI `python -m webapp.cli add-user NAME [--no-totp]`, `reset-password NAME`, `set-totp NAME on|off`, `cleanup`.

- [ ] **Step 1: Write the failing tests**

```python
def test_login_needs_password_and_code(conn, now):
    uri = add_user(conn, "carter", "correct horse battery", totp=True)
    code = pyotp.TOTP(parse_qs(urlparse(uri).query)["secret"][0]).at(now)
    assert user_for_session(conn, verify_login(conn, "carter", "correct horse battery", code, now=now), now=now) == "carter"
    with pytest.raises(LoginFailed): verify_login(conn, "carter", "correct horse battery", "000000", now=now)

def test_lockout_after_five_failures(conn, now): ...      # 5 bad → 6th with right details fails; ok after 15 min
def test_session_expires_after_setting(conn, now): ...    # session_hours "12" → None at now+12h+1s
def test_passwords_are_argon2_hashed(conn): ...           # stored hash startswith "$argon2"
def test_csrf_token_bound_to_session(): ...               # token for session A fails for session B
def test_audit_log_has_no_passwords(conn, now): ...       # audit rows mention "login failed carter", never the password text
def test_cli_add_user_prints_otpauth_uri(tmp_path, capsys): ...
```
Lockout and expiry read `db.get_setting`, never constants. Failed-login message is the same for unknown user, wrong password and wrong code.

- [ ] **Step 2: Verify fail** — `python -m pytest tests/webapp -q` → FAIL.
- [ ] **Step 3: Implement.** Session tokens: `secrets.token_urlsafe(32)`, stored hashed (sha256). Server secret from env `TEMPLATEMERGE_SECRET` (CLI refuses to run without it).
- [ ] **Step 4: Run** — `python -m pytest -q` → pass.
- [ ] **Step 5: Commit** — `feat(webapp): accounts, TOTP sign-in, sessions, CSRF, settings`

### Task 6: Batch store, uploads and path matching

**Files:**
- Create: `webapp/batches.py`
- Test: `tests/webapp/test_batches.py`

**Interfaces:**
- Consumes: Task 1 `Resolver`, `file_references`.
- Produces:
  - `BatchStore(root: Path)`; `.create(owner) -> str` (id `secrets.token_urlsafe(16)`); `.get(owner, batch_id) -> Path` (raises `NotFound` for a missing id or another owner's); `.list(owner) -> list[BatchInfo]`; `.delete(owner, batch_id)`; `.touch(owner, batch_id)`; `.cleanup(now, hours) -> int`.
  - `save_upload(batch_dir: Path, filename: str, stream, *, max_file: int, max_batch: int) -> list[str]` — saves under `batch_dir/"files"`; a `.zip` is extracted keeping folders; returns saved relative paths; raises `UploadRejected(message)`.
  - `UploadResolver(files_dir: Path)` — callable `Resolver`; `.ambiguous: dict[str, list[str]]`.
  - `file_status(batch_dir, workbook) -> list[tuple[FileRef, Literal["found", "missing", "ambiguous"]]]`.

- [ ] **Step 1: Write the failing tests**

```python
def test_windows_absolute_path_matches_by_name_ignoring_case(batch): ...   # "C:\\Users\\c\\BROCHURE.pdf" → files/brochure.pdf
def test_relative_path_wins_over_name(batch): ...                          # "Templates\\a.oft" → files/Templates/a.oft though files/x/a.oft exists
def test_same_name_in_two_folders_is_ambiguous(batch): ...                 # "a.oft" with files/x/a.oft and files/y/a.oft → ambiguous lists both
def test_already_resolved_upload_path_is_returned_unchanged(batch): ...    # rowplan re-resolves str(path)
def test_zip_slip_and_absolute_entries_rejected(batch): ...               # "../x", "/etc/x", "C:\\x", symlink entry → UploadRejected, nothing outside files/
def test_zip_bigger_than_batch_limit_rejected(batch): ...                 # counts uncompressed sizes before extracting
def test_same_name_upload_replaces(batch): ...
def test_other_owner_gets_not_found(store): ...
def test_cleanup_deletes_batches_idle_past_setting(store): ...
def test_unicode_file_names_kept(batch): ...                              # "Präsentation 日本.pdf"
```
- [ ] **Step 2: Verify fail.**
- [ ] **Step 3: Implement.** A miss returns `files_dir / PureWindowsPath(text).name` (does not exist, so the engine reports "not found"); an ambiguity returns the same and records it.
- [ ] **Step 4: Run** — full suite → pass.
- [ ] **Step 5: Commit** — `feat(webapp): batch folders, safe uploads, path matching`

### Task 7: Background runs and zips

**Files:**
- Create: `webapp/runs.py`
- Test: `tests/webapp/test_runs.py`

**Interfaces:**
- Consumes: `run_check`, `run_build(out_root=, progress=, resolve=)`, `FileAdapter`, `UploadResolver`.
- Produces: `RunManager(adapter_factory=FileAdapter, max_workers=2)`; `.start(batch_dir: Path, workbook: Path, mode: Literal["check", "build"]) -> str` (raises `AlreadyRunning`); `.status(batch_dir) -> RunStatus(state: Literal["idle", "running", "done", "failed"], done: int, total: int, report_text: str | None, zip_name: str | None)`. Build output goes to `batch_dir/"builds"`; zip `batch_dir/"zips"/"<workbook stem> YYYY-MM-DD HHMM.zip"` containing the emails and `report.txt`.

- [ ] **Step 1: Write the failing tests** (with `FakeOutlook` from `tests/fakes.py` as the adapter)

```python
def test_build_produces_zip_with_emails_and_report(batch): ...
def test_report_has_output_folder_note(batch): ...       # exact Global Constraints text
def test_oft_output_adds_warning(batch): ...              # any .oft email built → exact .oft warning text once, as a warning not an error
def test_ambiguous_upload_stops_batch_naming_both(batch): ...
def test_missing_file_message_says_upload_it(batch): ...
def test_second_start_while_running_refused(batch): ...
def test_zip_entry_names_keep_unicode(batch): ...
```
- [ ] **Step 2: Verify fail.**  - [ ] **Step 3: Implement** (ThreadPoolExecutor; status kept in memory and written to `batch_dir/"status.json"` so a restart shows `failed`, not `running`).
- [ ] **Step 4: Run** — full suite → pass.  - [ ] **Step 5: Commit** — `feat(webapp): background check/build runs and zips`

### Task 8: Pages, routes and security headers

**Files:**
- Create: `webapp/app.py`, `webapp/templates/{base,login,batches,batch,settings}.html`, `webapp/static/{site.css,progress.js}`
- Test: `tests/webapp/test_app.py`

**Interfaces:**
- Consumes: Tasks 5–7.
- Produces: `create_app(data_dir: Path, *, secret: str, adapter_factory=FileAdapter, clock=datetime.now) -> FastAPI`. Routes: `GET/POST /login`, `POST /logout`, `GET /` (batches), `POST /batches`, `GET /batches/{id}`, `POST /batches/{id}/files`, `POST /batches/{id}/check`, `POST /batches/{id}/build`, `GET /batches/{id}/status` (JSON), `GET /batches/{id}/zips/{name}`, `POST /batches/{id}/delete`, `GET /starter.xlsx`, `GET/POST /settings`.

- [ ] **Step 1: Write the failing tests**

```python
@pytest.mark.parametrize("method,path", ALL_ROUTES_EXCEPT_LOGIN)
def test_every_route_needs_sign_in(client, method, path): ...     # 303 to /login for pages, 401 for JSON/zip
def test_other_users_batch_is_404(client_a, client_b): ...       # page, status, zip, files, delete all 404
def test_post_without_csrf_rejected(signed_in): ...              # 403
def test_security_headers(signed_in): ...                        # Strict-Transport-Security, Content-Security-Policy "default-src 'self'", X-Frame-Options DENY, X-Content-Type-Options nosniff, Referrer-Policy no-referrer
def test_cookie_flags(client): ...                               # Secure; HttpOnly; SameSite=Strict
def test_full_flow_upload_check_build_download(signed_in): ...   # FakeOutlook adapter; zip downloads with Content-Disposition attachment
def test_uploads_are_never_served(signed_in): ...                # no route returns files/ content
def test_settings_page_changes_retention(signed_in): ...
def test_starter_workbook_downloads(signed_in): ...              # openpyxl opens it; has Settings/Attachments/Recipients
```
- [ ] **Step 2: Verify fail.**  - [ ] **Step 3: Implement** (no inline scripts, so CSP stays `'self'`; the batch page lists `file_status` and the last report, errors first).
- [ ] **Step 4: Run** — full suite → pass.  - [ ] **Step 5: Commit** — `feat(webapp): pages, routes, security headers`

### Task 9: Deployment and setup docs

**Files:**
- Create: `Dockerfile`, `deploy/docker-compose.yml`, `deploy/Caddyfile`, `deploy/setup.sh`, `deploy/update.sh`, `deploy/requirements.lock`, `deploy/.env.example`, `docs/web-setup.md`
- Modify: `docs/smoke-test.md` (new sections "Website: Outlook check" and "Website: server check"), `README.md` (short "Website" section)
- Test: `tests/webapp/test_deploy_files.py`

**Interfaces:** `deploy/setup.sh DOMAIN ADMIN_USER` run on the VPS over SSH; `deploy/update.sh` pulls and rebuilds.

- [ ] **Step 1: Write the failing tests** — `test_compose_runs_app_as_non_root` (Dockerfile has `USER` not root; compose mounts only `/data` writable, `read_only: true`), `test_env_example_has_no_real_secret`, `test_caddy_redirects_http_and_proxies_app`.
- [ ] **Step 2: Verify fail.**  - [ ] **Step 3: Write the files.** `setup.sh`: apt updates, `unattended-upgrades`, Docker, `ufw` allowing 22/80/443 inbound only, generate `TEMPLATEMERGE_SECRET` into `/opt/templatemerge/.env` (mode 600), `docker compose up -d`, hourly `cleanup` (systemd timer or compose service), then `add-user`. `docs/web-setup.md`: Carter's steps (OVH account + VPS Ubuntu 24.04, buy domain, A record, reverse DNS = domain, SSH key from the Mac), then the script. Smoke test: open a built .msg in the work computer's classic Outlook (opens as new unsent email, formatting, inline images, attachments, recipients); same for .oft; from the VPS `nc -vz` to Gmail's and Outlook.com's MX on port 25; `dig -x <ip>` equals HELO name.
- [ ] **Step 4: Run** — full suite → pass; `docker compose -f deploy/docker-compose.yml config` succeeds if Docker is available (skip if not, and say so).
- [ ] **Step 5: Commit** — `feat(deploy): Docker Compose, Caddy, setup scripts and docs`

### Task 10: Address check on the site (after emailcheck lands)

Starts only when the `emailcheck` package from `/mnt/project-files/2026-12-01-emailcheck-design.md` is merged into the branch this one builds on. Its interfaces then come from that package: `verify.check_addresses(addresses, options, resolver, prober, cache, clock, progress)`, `settings` reader, `report` writer.

**Files:** Modify `webapp/runs.py`, `webapp/app.py`, templates; Create `webapp/templates/addresses.html`; Test `tests/webapp/test_addresses.py`.

- [ ] **Step 1: Failing tests** — `test_check_runs_address_check_at_workbook_level` (fake resolver/prober), `test_build_zip_contains_address_check_xlsx`, `test_address_page_accepts_pasted_list_and_upload`, `test_helo_defaults_to_site_setting_and_workbook_overrides`, `test_clear_cache_button_empties_cache`, `test_cache_path_is_inside_data_dir`.
- [ ] **Step 2: Verify fail.**  - [ ] **Step 3: Implement** (cache file `data_dir/"emailcheck-cache.json"`; HELO from site setting `helo_name`, workbook Settings override).
- [ ] **Step 4: Run** — full suite → pass.  - [ ] **Step 5: Commit** — `feat(webapp): address check page and batch integration`
