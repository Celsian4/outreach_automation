# Putting the website online

About an hour, most of it waiting. You need: the Mac, a phone with an authenticator app
(Google Authenticator, Microsoft Authenticator or similar) and a payment card.
Below, `203.0.113.10` stands for your server's address and `example.com` for your domain:
type your own instead.

## 1. Make an SSH key on the Mac

An SSH key is how the Mac proves it's you when it connects to the server.

1. Open **Terminal** (Applications > Utilities > Terminal).
2. Type `ssh-keygen -t ed25519` and press Return. Press Return at each question
   (or type a passphrase you'll remember when it asks for one).
3. Type `cat ~/.ssh/id_ed25519.pub` and press Return. It prints one line starting with
   `ssh-ed25519`. Keep the window open: you'll copy that whole line in step 3.

## 2. Make an OVHcloud account

Go to <https://www.ovhcloud.com>, choose **Log in > Create an account**, and fill it in.

## 3. Rent the server (VPS)

1. In the OVHcloud site, open **Bare Metal Cloud > Virtual Private Servers** and order a VPS.
   The smallest current model is enough if it has at least 4 GB of memory.
2. Choose the image **Ubuntu 24.04**.
3. Where it asks for an **SSH key**, paste the line from step 1.
4. Finish the order. When the server is ready (an email arrives, usually within minutes),
   note its **IPv4 address**, e.g. `203.0.113.10` (also shown on the VPS's page).

## 4. Buy a domain

In the OVHcloud site, open **Web Cloud > Domain names > Order** and buy a name, e.g.
`example.com`. (A domain from any other seller works too; the steps are similar.)

## 5. Point the domain at the server (A record)

1. Open **Web Cloud > Domain names >** your domain **> DNS zone**.
2. If there are already **A** or **AAAA** entries with an empty sub-domain, delete them.
3. **Add an entry > A**: leave *Sub-domain* empty, *Target* = the server's IPv4 address.
   Don't add an AAAA entry.
4. Wait until it works: in Terminal, `dig +short example.com` prints the server's address.
   This can take up to an hour.

## 6. Set the server's reverse DNS to the domain

1. Open **Bare Metal Cloud > Network > Public IP Addresses** (or the VPS's page, *IP* section).
2. Next to the server's IPv4 address, click **...** > **Modify the reverse path** and enter
   `example.com`. (It only accepts this once step 5 works.)
3. Check it in Terminal: `dig +short -x 203.0.113.10` prints `example.com.`

## 7. Connect to the server and set it up

1. In Terminal: `ssh ubuntu@203.0.113.10`. The first time it asks
   *Are you sure you want to continue connecting?* Type `yes`. The prompt now shows the server.
2. Get the code:
   `git clone https://github.com/Celsian4/outreach_automation.git`
   If it asks for a user name, the project is private. Type `exit`, then copy the code from
   the Mac instead. Don't copy the whole folder: it may hold workbooks with people's
   addresses, which don't belong on the server. This copies only the project's own files:

   ```
   cd ~/outreach_automation
   git archive --format=tar HEAD | ssh ubuntu@203.0.113.10 'mkdir -p outreach_automation && tar -xf - -C outreach_automation'
   ```

   (If the project folder is elsewhere, type `cd ` and drag the folder into the Terminal
   window.) Then connect again as in 1.
3. Run the setup, with your domain and the user name you want to sign in with:
   `sudo bash outreach_automation/deploy/setup.sh example.com carter`
   It takes 5–10 minutes. At the end it asks for your new password twice (at least 12
   characters; nothing shows while you type).
4. It prints a square **QR code**. In the authenticator app, add an account and scan it.
   If it doesn't scan, make the Terminal window bigger and run
   `qrencode -t ANSIUTF8 '...'` with the `otpauth://` line printed just above the square
   between the quotes.
5. Type `exit` to leave the server.

## 8. Sign in

Open `https://example.com` in the browser. Sign in with your user name, password and the
6-digit code from the authenticator app. Then do the checks in `templatemerge/docs/smoke-test.md`
("Website: server check" and "Website: Outlook check").

## Record search on the server (optional)

The **Record search** page needs an index built on the Mac (`crecsearch/README.md`) and a
few one-time server steps. `setup.sh` and `update.sh` do most of it: they ask once for your
api.data.gov key (`GOVINFO_API_KEY`, free from <https://api.data.gov/signup/>; Return skips
it; it is written only to `/opt/templatemerge/.env`, mode 600), install the nightly update
timer, and install the swap command described below.

1. **Disk.** The website's image grows by roughly 1-2 GB (CPU-only torch and the embedding
   model are baked in), and the index takes more: its database file (`record.db`, the text
   and its keyword index) is most of it, the meaning-search vectors about 2 GB for 1994 on.
   Check on the server with `df -h /` (the VPS-1 has 40 GB; the `update.sh` run prunes old
   images; rebuilding the image also needs the old and new one on disk for a moment).
   Each `crecsearch sync` needs room for one new copy of `record.db` and of the vector files
   that changed (unchanged vector files are hard-linked from the index in use, not copied),
   plus 1 GB or 10% to spare. It checks this on the server before copying and stops with
   "The server has ... free ... but this sync needs about ..." if there isn't room. As soon
   as the new copy is switched in, the old one is deleted (no second copy is kept: the Mac
   has the index, and syncing again restores it). To make room: `docker image prune -a`
   (unused images), or a bigger disk.
2. **SSH key for `sync`.** The Mac already connects as `ubuntu` with the key from step 1.
   `crecsearch sync` uses the same login, so nothing more is needed if
   `ssh ubuntu@203.0.113.10` works without a password prompt. (Otherwise add the Mac's
   `~/.ssh/id_ed25519.pub` line to `~/.ssh/authorized_keys` on the server.)
3. **Let that login run the swap command, and only that.** On the server:
   `sudo visudo -f /etc/sudoers.d/crecsearch` and put exactly one line in the file. It names
   the login that `crecsearch sync` uses (`ubuntu`, as in `ubuntu@203.0.113.10` here and in
   `crecsearch/README.md`); change `ubuntu` to your login if different:

   ```
   ubuntu ALL=(root) NOPASSWD: /usr/local/bin/crecsearch-swap-in
   ```

   `/usr/local/bin/crecsearch-swap-in` is installed by `setup.sh`/`update.sh`. It accepts only
   folders inside `/opt/templatemerge/data/record` and runs `crecsearch swap-in` inside a
   one-off indexer container. It gives the login no other root rights.
4. **First sync** (on the Mac, after `crecsearch index`):
   `crecsearch sync ubuntu@203.0.113.10:/opt/templatemerge/data/record`

The nightly update runs at the site's **update_hour** setting (default 3 = 03:00) in the
site's time zone (`TEMPLATEMERGE_TZ` in `/opt/templatemerge/.env`; UTC if that is missing),
through `crecsearch-update.timer`. Both are read when `setup.sh`/`update.sh` runs, so after
changing either run `update.sh` again. It does nothing until the first sync.
Check it: `systemctl list-timers crecsearch-update.timer`, and its last run:
`journalctl -u crecsearch-update.service -e`. Run it by hand:
`sudo systemctl start crecsearch-update.service`. It uses one CPU core
(`CRECSEARCH_CPUS=2` in `/opt/templatemerge/.env` changes that, then run `update.sh`) and up
to 2 GB of memory. While it runs, `crecsearch sync` from the Mac refuses to swap (it says
"The nightly Record update is running on the server"); run the sync again afterwards.

If the Record search page says **"Search model not installed"**, the model download failed
when the image was built (the build printed a `WARNING: the Record search model MODEL_ID=...`
line); the rest of the site works. A gated model needs `HF_TOKEN=...` in
`/opt/templatemerge/.env` and another `update.sh`: see "Search model" in
`crecsearch/README.md`.

## Later

Connect with `ssh ubuntu@203.0.113.10`, then:

* **Update the website:** `sudo bash /opt/templatemerge/src/deploy/update.sh`
  (not while someone is building a batch). If you copied the code from the Mac in step 7,
  first copy the new code the same way, straight into the installed folder (on the Mac):
  `git archive --format=tar HEAD | ssh ubuntu@203.0.113.10 'sudo tar -xf - -C /opt/templatemerge/src'`
* **Run the setup again** (e.g. a new domain): always from the installed copy,
  `sudo bash /opt/templatemerge/src/deploy/setup.sh example.com carter`. (The setup refuses
  to run from `~/outreach_automation` once the site is installed, because that older copy
  would undo updates.)
* **Add a person:** `sudo /opt/templatemerge/compose.sh exec app python -m webapp.cli add-user NAME`
  and let them scan the QR code that `qrencode -t ANSIUTF8 '...'` draws from the printed
  `otpauth://` line.
* **Forgotten password:** `sudo /opt/templatemerge/compose.sh exec app python -m webapp.cli reset-password NAME`
* **New phone:** `sudo /opt/templatemerge/compose.sh exec app python -m webapp.cli set-totp NAME on`
* **Let a person correct misread text on the search site:** `sudo /opt/templatemerge/compose.sh exec app python -m webapp.cli set-correct NAME on`
  (`off` takes it away; `list-users` shows who may). The server mounts the index read-only for the
  site, so corrections made there are saved but not yet searchable.
* **Remove a person:** `sudo /opt/templatemerge/compose.sh exec app python -m webapp.cli remove-user NAME`
  deletes their account and their batches and signs them out at once.
* **Time zone:** the site shows times (batch list, zip names, reports) in New York time.
  For another zone, change `TEMPLATEMERGE_TZ=America/New_York` in `/opt/templatemerge/.env`
  (`sudo nano /opt/templatemerge/.env`; e.g. `America/Chicago`, `Europe/London`), then run
  `sudo /opt/templatemerge/compose.sh up -d`.
* **Something's wrong:** `sudo /opt/templatemerge/compose.sh logs --tail 100` shows the
  latest messages. Logs are kept for 14 days.

Everything the site stores is in `/opt/templatemerge/data`; the secret is in
`/opt/templatemerge/.env` (readable only by the administrator; never share it).
