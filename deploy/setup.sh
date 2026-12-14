#!/usr/bin/env bash
set -euo pipefail
# One-time server setup for the website on a fresh Ubuntu 24.04 VPS (see docs/web-setup.md).
#
#   sudo bash deploy/setup.sh DOMAIN ADMIN_USER
#
# Run it from the project folder on the server. It is safe to run again (then from
# /opt/templatemerge/src/deploy/setup.sh): it keeps the existing
# secret, data and accounts. It installs updates, automatic security updates, Docker and a
# firewall (inbound 22, 80, 443 only), copies the code to /opt/templatemerge/src, writes the
# secret to /opt/templatemerge/.env (mode 600), starts the site, schedules the hourly cleanup
# and creates the first account (it asks for a password and prints the authenticator QR code).
# It also asks once for the api.data.gov key of the Record search, installs the nightly index
# update and the "crecsearch-swap-in" command that "crecsearch sync" uses (docs/record-search.md).

usage() { echo "Usage: sudo bash deploy/setup.sh DOMAIN ADMIN_USER   (e.g. mail.example.com carter)" >&2; exit 2; }
[[ $# -eq 2 ]] || usage
DOMAIN=$(printf '%s' "$1" | tr '[:upper:]' '[:lower:]')
ADMIN=$2
[[ $DOMAIN =~ ^([a-z0-9]([a-z0-9-]{0,61}[a-z0-9])?\.)+[a-z]{2,63}$ ]] || { echo "Not a domain name: $1" >&2; usage; }
[[ $ADMIN =~ ^[A-Za-z0-9._-]{1,64}$ ]] || { echo "Use letters, digits, dot, dash or underscore for the user name." >&2; usage; }
if [[ $EUID -ne 0 ]]; then exec sudo bash "$0" "$@"; fi

BASE=/opt/templatemerge
SRC=$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)
APP_UID=10001  # the Dockerfile's "app" user
COMPOSE="$BASE/compose.sh"
export DEBIAN_FRONTEND=noninteractive

# Once installed, the code in $BASE/src is the copy update.sh keeps current; copying another
# (older) folder over it would roll the site back, so a re-run must start from there.
if [[ "$SRC" != "$BASE/src" && -e "$BASE/src" ]]; then
    echo "The website is already installed in $BASE/src. Run this instead:" >&2
    echo "  sudo bash $BASE/src/deploy/setup.sh $DOMAIN $ADMIN" >&2
    exit 1
fi

step() { printf '\n==> %s\n' "$*"; }

# Keep existing config files on upgrades instead of asking (and never stop to ask).
APT_OPTS=(-y -o Dpkg::Options::=--force-confdef -o Dpkg::Options::=--force-confold)

step "Installing updates"
apt-get update
apt-get "${APT_OPTS[@]}" upgrade
apt-get "${APT_OPTS[@]}" install ca-certificates curl git openssl rsync ufw unattended-upgrades qrencode dnsutils netcat-openbsd

step "Turning on automatic security updates"
cat > /etc/apt/apt.conf.d/20auto-upgrades <<'EOF'
APT::Periodic::Update-Package-Lists "1";
APT::Periodic::Unattended-Upgrade "1";
EOF
cat > /etc/apt/apt.conf.d/52templatemerge-reboot <<'EOF'
// Restart at 04:00 when an update needs it (the site comes back on its own).
Unattended-Upgrade::Automatic-Reboot "true";
Unattended-Upgrade::Automatic-Reboot-Time "04:00";
EOF
systemctl enable --now unattended-upgrades

step "Keeping logs for 14 days"
# The containers log to the journal (see docker-compose.yml), and so does the hourly cleanup.
install -d -m 755 /etc/systemd/journald.conf.d
cat > /etc/systemd/journald.conf.d/50-templatemerge.conf <<'EOF'
[Journal]
MaxRetentionSec=14day
EOF
systemctl restart systemd-journald

step "Installing Docker"
if ! command -v docker >/dev/null || ! docker compose version >/dev/null 2>&1; then
    install -m 0755 -d /etc/apt/keyrings
    curl -fsSL https://download.docker.com/linux/ubuntu/gpg -o /etc/apt/keyrings/docker.asc
    chmod a+r /etc/apt/keyrings/docker.asc
    echo "deb [arch=$(dpkg --print-architecture) signed-by=/etc/apt/keyrings/docker.asc] https://download.docker.com/linux/ubuntu $(. /etc/os-release && echo "$VERSION_CODENAME") stable" \
        > /etc/apt/sources.list.d/docker.list
    apt-get update
    apt-get "${APT_OPTS[@]}" install docker-ce docker-ce-cli containerd.io docker-buildx-plugin docker-compose-plugin
fi
systemctl enable --now docker

step "Setting up the firewall (inbound SSH, HTTP, HTTPS only)"
# Outgoing traffic stays open (the address check will need port 25). Only Caddy publishes
# ports (80, 443); Docker opens published ports itself, so nothing else may publish one.
ufw default deny incoming
ufw default allow outgoing
ufw allow 22/tcp
ufw allow 80/tcp
ufw allow 443
ufw --force enable

step "Copying the website code to $BASE/src"
install -d -m 755 "$BASE"
if [[ "$SRC" != "$BASE/src" ]]; then
    rsync -a --no-owner --no-group --delete --exclude '/.env' --exclude '/data/' "$SRC/" "$BASE/src/"
fi
install -d -m 711 "$BASE/data"
chown "$APP_UID:$APP_UID" "$BASE/data"
# The Record search index folder. The site reads it, the indexer container (uid $APP_UID)
# writes it, and the ssh user who runs "crecsearch sync" on the Mac must be able to create the
# incoming-* copy folders in it: so group-writable for that user's group (the data folder
# above is 711: others can pass through but not list it).
install -d -m 2775 "$BASE/data/record"
if [[ -z ${SUDO_GID:-} ]]; then
    echo "Warning: SUDO_GID is not set (this was run as root, not with sudo from your login), so" >&2
    echo "  $BASE/data/record gets the app's group and 'crecsearch sync' from the Mac will fail" >&2
    echo "  with 'Permission denied'. Fix: sudo chgrp YOUR-SSH-LOGIN $BASE/data/record" >&2
fi
chown "$APP_UID:${SUDO_GID:-$APP_UID}" "$BASE/data/record"

step "Writing the server secret to $BASE/.env"
# TEMPLATEMERGE_TZ: the site's time zone (batch times, zip names, reports); change it in
# $BASE/.env and run "sudo $COMPOSE up -d". A re-run keeps the zone already chosen.
TZ_DEFAULT=America/New_York
if [[ ! -f "$BASE/.env" ]]; then
    (umask 077; printf 'TEMPLATEMERGE_SECRET=%s\nTEMPLATEMERGE_DOMAIN=%s\nTEMPLATEMERGE_TZ=%s\n' \
        "$(openssl rand -hex 32)" "$DOMAIN" "$TZ_DEFAULT" > "$BASE/.env")
else
    sed -i "s/^TEMPLATEMERGE_DOMAIN=.*/TEMPLATEMERGE_DOMAIN=$DOMAIN/" "$BASE/.env"
    grep -q '^TEMPLATEMERGE_TZ=' "$BASE/.env" || echo "TEMPLATEMERGE_TZ=$TZ_DEFAULT" >> "$BASE/.env"
fi
chown root:root "$BASE/.env"
chmod 600 "$BASE/.env"

step "Record search key (api.data.gov, for the nightly index update)"
bash "$BASE/src/deploy/ask-govinfo-key.sh"

cat > "$COMPOSE" <<EOF
#!/bin/sh
# Written by deploy/setup.sh: docker compose for the website, with the server's .env.
exec docker compose --env-file $BASE/.env -f $BASE/src/deploy/docker-compose.yml "\$@"
EOF
chmod 755 "$COMPOSE"

step "Building and starting the website"
bash "$BASE/src/deploy/build-image.sh"
"$COMPOSE" up -d
ready=no
for _ in $(seq 60); do
    if "$COMPOSE" exec -T app python -c \
        "import urllib.request; urllib.request.urlopen('http://127.0.0.1:8000/login')" 2>/dev/null; then
        ready=yes
        break
    fi
    sleep 2
done
if [[ $ready != yes ]]; then
    echo "The website didn't start. Its log: sudo $COMPOSE logs app" >&2
    exit 1
fi

step "Scheduling the hourly cleanup"
install -m 644 "$BASE/src/deploy/templatemerge-cleanup.service" /etc/systemd/system/
install -m 644 "$BASE/src/deploy/templatemerge-cleanup.timer" /etc/systemd/system/
systemctl daemon-reload
systemctl enable --now templatemerge-cleanup.timer

step "Installing the command that 'crecsearch sync' uses and the nightly Record update"
install -m 755 "$BASE/src/deploy/crecsearch-swap-in" /usr/local/bin/crecsearch-swap-in
bash "$BASE/src/deploy/install-search-timer.sh"

step "Creating the account '$ADMIN'"
# The command runs on this terminal (a TTY, nothing piped), so the password prompt doesn't
# echo; the CLI writes the authenticator URI to a mode-600 file in the data folder (/data in
# the container), which is read for the QR code and deleted.
uri_file="$BASE/data/.setup-otpauth"
rm -f "$uri_file"
trap 'rm -f "$uri_file"' EXIT
if "$COMPOSE" exec app python -m webapp.cli add-user "$ADMIN" --uri-file /data/.setup-otpauth; then
    uri=$(tr -d '\r' < "$uri_file" 2>/dev/null | grep -o 'otpauth://[^[:space:]]*' | head -n 1 || true)
    rm -f "$uri_file"
    if [[ -n "$uri" ]]; then
        echo
        echo "Scan this with the authenticator app on your phone:"
        echo "$uri"
        qrencode -t ANSIUTF8 "$uri"
    fi
else
    echo "The account wasn't created (see the message above). If it already exists, that's fine;"
    echo "to change its password: sudo $COMPOSE exec app python -m webapp.cli reset-password $ADMIN"
fi

step "Done"
echo "Open https://$DOMAIN in your browser and sign in."
echo "(The first visit can take a minute while the HTTPS certificate is fetched.)"
