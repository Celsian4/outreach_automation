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
"$COMPOSE" up -d --remove-orphans
docker image prune -f
echo "Updated."
