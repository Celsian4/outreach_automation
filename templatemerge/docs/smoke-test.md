# Windows smoke test (Task 10)

Run these on the PC with classic Outlook. Each step says what you should see.

1. **Install:** in the `templatemerge` folder, `python -m pip install -e ".[dev]"`.
2. **Make a test template** in classic Outlook: a body like the one below, your
   signature with its logo, a colleague picked from the address book in CC,
   a non-default font (e.g. Arial 10) for the whole body, and a link whose
   address ends in `?ref={FirstName}`. Save it as
   `C:\Mail\Test\Templates\Standard.oft` (*File > Save As > Outlook Template*).

   ```
   Hi {FirstName},

   [Intro]
   I hope things are going well at {Company}.
   [/Intro]

   Thanks [Why]for your interest[/Why] in the spring program.
   ```
3. **Capture its HTML:** `python scripts\capture_template_html.py "C:\Mail\Test\Templates\Standard.oft"`,
   then `python -m pytest tests\test_real_html.py`. Expected: all pass, including
   the `outlook_real.html` cases. Send `tests\fixtures\outlook_real.html` back if anything fails.
4. **Starter workbook:** `templatemerge new-workbook "C:\Mail\Test\Merge.xlsx"`.
   Add `Company`, `Intro` and `Why` columns, put a small PDF on the Attachments tab, and fill two rows:
   * Row 2: your own address in To, `Intro` = `Great to see you last week, {FirstName}.`, CC = `+ ` another address of yours.
   * Row 3: your own address in To, `Attachments` = `(none)`.
5. **Check, then build:** `templatemerge check "C:\Mail\Test\Merge.xlsx"`, then double-click `Build.bat`.
   Expected: a dated folder with 2 `.oft` files and `report.txt` with no errors;
   nothing new in Outlook's Drafts folder.
6. **Open each .oft in classic Outlook.** Expected: logo shows inline (not as an
   attachment); the CC colleague is underlined/resolved with no "check names"
   prompt; row 2 has the tailored intro in the same font as the rest, both CCs
   and the PDF; row 3 has the standard intro and no PDF; the link ends in
   `?ref=` plus the first name. Also check that a non-ASCII subject (e.g. "Café")
   survives in the `.oft`.
7. **Repeat with `Output format` = `msg`** and build again. Expected: a second folder, `.msg` files.
8. **Sender check:** your boss opens one `.oft` and one `.msg` from the shared
   folder and sends each to you. Expected: both arrive **from your boss's
   account**, with attachments and formatting intact. If the `.msg` comes from
   the wrong account, use `oft` (already noted in the README's Troubleshooting).

## Website: Outlook check

Do this once after the website is online, and again after an update that touches .msg/.oft
saving. You need the work computer with classic Outlook.

1. **Make a test batch on the website:** upload a workbook with two rows whose
   `Template` is a .msg template and an .oft template (or two batches, one each), with
   `Output format` = `same as template`. Use a template with a non-default font, bold text, a
   link, your signature's logo (inline image), a CC picked from the address book, and an
   attachment on the Attachments tab; put your own address in To. Upload the templates and
   the attachment, then **Build** and download the zip.
2. **Unzip it on the work computer** and double-click the built `.msg`, then the built `.oft`.
   Expected for each, in classic Outlook:
   * it opens as a **new, unsent email** (a compose window with a *Send* button), not as a
     received message; the .oft opens as a new message from the template;
   * formatting is intact: font, bold, the link (hover shows the right address);
   * the logo shows **inside the body**, not as an attachment;
   * the attachment is attached, and only on the row that should have it;
   * To and CC are the right people and resolved (underlined, no "check names" prompt);
   * nothing new appears in Drafts or Sent until you act.
3. Close both without sending. If either step fails, send the file and the batch's
   `report.txt` back. When the `.oft` passes, say so: the website's .oft warning
   ("haven't been checked in Outlook yet") can then be removed.
4. **Font choice:** type `Georgia` in the batch page's *Font for the emails* box, Build
   again, and open the new .msg and .oft. Expected: all body text, including the
   signature and the tailored intro, is in Georgia (click into it: the Font box on
   Outlook's ribbon says Georgia), sizes, bold and the link are unchanged, and new text
   you type also comes out in Georgia. Then give one row `Font` = `same as template`:
   that email keeps the template's own font.

## Website: server check

Do this once after `deploy/setup.sh`. Connect with `ssh ubuntu@<server address>` (see
`docs/web-setup.md`), then:

1. **Outgoing port 25 is open** (the address check needs it):
   * `dig +short MX gmail.com` lists mail servers; pick one, e.g.
     `gmail-smtp-in.l.google.com`, and run `nc -vz -w 10 gmail-smtp-in.l.google.com 25`.
   * `dig +short MX outlook.com`; pick the listed name (e.g.
     `outlook-com.olc.protection.outlook.com`) and run `nc -vz -w 10 <that name> 25`.
   * Expected: both print `succeeded` (or `open`). A timeout means port 25 is blocked: ask
     OVHcloud support to unblock outgoing port 25 for the VPS.
2. **Reverse DNS matches the HELO name:** `dig +short -x <server address>` prints the
   domain with a dot at the end (`example.com.`), and `dig +short <domain>` prints the server
   address. The HELO name is the Settings page's *Sender name (HELO)*, or the site's domain
   when that is blank; the two must be the same name.
3. **HTTPS:** `http://<domain>` in a browser ends up on `https://<domain>` with a padlock
   (no certificate warning).
4. **Sign-in with the authenticator:** sign in with user name, password and the 6-digit code
   from the authenticator app; you reach the batches page. Signing in with a wrong code fails.
5. **Lockout after 5 bad attempts:** sign out, then try to sign in to your own account with a
   wrong password 5 times. The 6th try, with the **right** password and code, is refused too.
   On the server, this shows `account locked <name>` among the latest events:

   ```
   sudo /opt/templatemerge/compose.sh exec -T app python -c "import sqlite3; print(sqlite3.connect('/data/site.db').execute('SELECT event FROM audit ORDER BY id DESC LIMIT 3').fetchall())"
   ```

   After 15 minutes the right password and code work again.
6. **Firewall:** `sudo ufw status` lists only 22/tcp, 80/tcp and 443 (plus their v6 lines).
7. **Hourly cleanup:** `systemctl list-timers templatemerge-cleanup.timer` shows the next run,
   and `journalctl -u templatemerge-cleanup --since today` shows "Removed ... session(s) and ...
   idle batch(es)".
