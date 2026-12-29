# Templatemerge Website – Design (repository copy)

The approved design is the Claude Doc "Templatemerge Website – Design"
(https://claude.ai/artifact/UrBvVYo9j1x8e2ENoAvx4f), approved by Carter on 2026-12-03.
This copy records its requirements so builders and reviewers can work from the repository.

## Why and what
A private website runs templatemerge and the address check so Carter can use them from the
Windows work computer (classic Outlook, can't run code). Upload a workbook, templates and
attachments; Check; Build; download a zip of unsent .msg files plus report.txt. The same
server runs the address check's mailbox probe (port 25), which Carter's home network blocks.
The site is a third front end on the same engine; no merge rule changes. Every default can be
changed in Settings or per row (Carter's principle), including the site's own defaults.

## Goals
- Browser: upload workbook + files it names (several at once or a zip), Check, Build, download zip.
- Same report as the CLI, on the page and as report.txt in the zip.
- Address check as its own page and inside Check/Build, with working mailbox probes.
- Starter workbook download. Private: only people Carter adds can sign in.
- One engine for every front end: the site has no merge logic.

## Non-goals
Sending email or touching anyone's Outlook/Drafts; editing templates/workbooks in the browser;
a library of past batches; other people's accounts/teams/billing; New Outlook.

## Anti-goals
- Anyone without a login reaches a page, upload or download.
- Uploaded data or built emails outlive the retention setting.
- A file built without Outlook behaves differently in classic Outlook (formatting, inline
  images, recipients, opens as received instead of draft) and nobody was told.
- The server's IP is blocklisted because of probing.
- One person's batch is visible to or mixed with another's.

## Constraints
- No Outlook on the server: read templates with extract-msg, write .msg with msgforge (MIT,
  1.0); aspose-email-foss is the fallback. Only `templatemerge/msgfile.py` imports them.
- .oft output has no documented writer; until it passes the Outlook check, `Output format = oft`
  builds with a warning.
- Port 25: OVH VPS open by default; AWS/Azure/GCP/DigitalOcean/Hetzner/Vultr blocked by default.
  HELO name must match the server's reverse DNS.
- `build.OutlookAdapter` (read_template, build) is the seam; `outlook.py` stays unchanged.

## How it works
1. Sign in (username, password, authenticator code).
2. New batch: upload the workbook; the page lists every file it names (Settings template, row
   Template, Attachments tab, row Attachments), found or missing.
3. Add files (multi-select or one zip). 4. Check (run_check + address check), report on page.
5. Build: run_build into the batch folder; offer `<workbook name> YYYY-MM-DD HHMM.zip`
   (emails, report.txt, address check.xlsx when it ran).
6. Re-upload a changed file into the same batch: same name replaces, rest kept; each build its
   own zip; old zips downloadable until the batch is deleted.

Path matching: same relative path (zip kept folders), else file name alone ignoring case. Two
uploads with that name where only the name can decide stop the batch, naming both. Missing =
today's "not found" error + "upload it on the batch page". `Output folder` ignored on the site
with a one-line report note.

Long runs: Check/Build in the background with a progress bar from `progress(done, total)`; one
run per batch at a time; closing the tab doesn't stop it.

Retention (defaults, all site settings): batch deleted 24 h after last use (Delete button deletes
at once); address cache 7 days per entry (Clear cache button); server logs 14 days, no contents
or addresses. Hourly cleanup. Each person sees only their own batches.

Sign-in and security: accounts only from the server CLI (`webapp add-user`); argon2 hashes;
TOTP required by default (can be turned off per account); HTTPS only; sessions 12 h; 5 failed
sign-ins lock 15 min; uploads ≤ 50 MB per file, ≤ 200 MB per batch; CSRF on every form;
Secure/HttpOnly/SameSite cookies; HSTS, CSP, no framing; sign-ins and account changes logged
without contents; random batch ids also checked against the owner; uploads never served back
except inside the built zip; container runs as non-root with only its data folder writable.

Site settings also hold the address check's server defaults (`Sender name (HELO)` = site domain).
A workbook's Settings tab overrides per batch; a row overrides per address.

## Hosting
One OVH VPS (Ubuntu 24.04), Docker Compose (app + Caddy for HTTPS), a domain Carter buys
(e.g. from OVH). Carter: OVH account + VPS, domain + A record, reverse DNS, SSH key from the Mac.
Then `deploy/setup.sh` over SSH from the Mac (Docker, firewall 22/80/443 inbound, unattended
upgrades, app, Carter's account). Updates scripted. Secrets only in a server-side `.env`.

## Verification
Failing test first; pytest green. FileAdapter round trip. Web tests (auth on every route,
lockout, isolation, path matching, cleanup). Manual Outlook check on the work computer's classic
Outlook (opens as unsent draft, formatting, inline images, attachments, recipients) and for .oft
before its warning goes. Manual server check (port 25, reverse DNS, known addresses).

## Order of work
1. FileAdapter + path hook. 2. Site for templatemerge + deploy. 3. Address check page and
integration once the emailcheck package exists.

## Designer's calls
msgforge/extract-msg; 24 h batches, 7 d cache; TOTP on by default; FastAPI + server-rendered
pages, Docker Compose, Caddy; Output folder ignored on the site; 50 MB / 200 MB limits.
Left to the builder: styling and wording, zip naming details, progress UI, Docker details, log
format, cleanup scheduling.

## Change after approval (Carter, 2026-12-03)
Both .oft and .msg must be savable. By default an email is saved in the same format as its
template (`Output format = same as template`, new default for CLI and website); `oft`/`msg`
still force one format. No format conversion is needed for now.
