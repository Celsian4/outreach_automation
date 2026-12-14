#!/usr/bin/env bash
set -euo pipefail
# Update the website to the newest code and rebuild it (see docs/web-setup.md).
#
#   sudo bash /opt/templatemerge/src/deploy/update.sh
#
# Data, accounts and the secret are kept. A check or build that is running is cut off by the
# restart, so update when nobody is building.

if [[ $EUID -ne 0 ]]; then exec sudo bash "$0" "$@"; fi
BASE=/opt/templatemerge
COMPOSE="$BASE/compose.sh"
cd "$BASE/src"

if [[ -d .git ]]; then
    git pull --ff-only
else
    echo "$BASE/src is not a git checkout; copy the new code there first, then run this again." >&2
fi

install -m 644 deploy/templatemerge-cleanup.service deploy/templatemerge-cleanup.timer /etc/systemd/system/
systemctl daemon-reload

"$COMPOSE" build --pull
install -d -m 711 "$BASE/data"
if [[ ! -d "$BASE/data/record" ]]; then  # first update after the Record search was added
    install -d -m 2775 "$BASE/data/record"
    chown "10001:${SUDO_GID:-10001}" "$BASE/data/record"
fi
bash deploy/ask-govinfo-key.sh
"$COMPOSE" up -d --remove-orphans
install -m 755 deploy/crecsearch-swap-in /usr/local/bin/crecsearch-swap-in
# The nightly time follows the site's update_hour setting as of now.
bash deploy/install-search-timer.sh
docker image prune -f
echo "Updated."
