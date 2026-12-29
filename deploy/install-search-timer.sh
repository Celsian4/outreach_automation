#!/usr/bin/env bash
set -euo pipefail
# Installs the Record search's nightly timer; called by setup.sh and update.sh (as root).
# The run time is the site's "update_hour" setting (default 3), read once from the running
# site (if the site isn't answering, the hour is 3), in the site's time zone TEMPLATEMERGE_TZ
# from the server's .env (UTC if unset or unknown). Changing either later means running
# update.sh again.

BASE=/opt/templatemerge
COMPOSE="$BASE/compose.sh"
UNIT_DIR=/etc/systemd/system
ZONEINFO=/usr/share/zoneinfo

hour=$("$COMPOSE" exec -T app python -c '
import os
from pathlib import Path
from webapp import db
conn = db.connect(db.db_path(Path(os.environ["TEMPLATEMERGE_DATA"])))
print(db.get_setting(conn, "update_hour"))
' 2>/dev/null | tr -d '[:space:]') || hour=3
[[ $hour =~ ^([0-9]|1[0-9]|2[0-3])$ ]] || hour=3

tz=$({ grep '^TEMPLATEMERGE_TZ=' "$BASE/.env" 2>/dev/null || true; } | tail -n 1 | cut -d= -f2- | tr -d '[:space:]')
if ! [[ $tz =~ ^[A-Za-z][A-Za-z0-9_+-]*(/[A-Za-z0-9_+-]+)*$ && -f "$ZONEINFO/$tz" ]]; then
    [[ -z $tz ]] || echo "Unknown time zone TEMPLATEMERGE_TZ=$tz; the nightly update uses UTC." >&2
    tz=UTC
fi
when="$(printf '%02d' "$hour"):00 $tz"

install -m 644 "$BASE/src/deploy/crecsearch-update.service" "$UNIT_DIR/"
sed "s|^OnCalendar=.*|OnCalendar=*-*-* $when|" \
    "$BASE/src/deploy/crecsearch-update.timer" > "$UNIT_DIR/crecsearch-update.timer"
chmod 644 "$UNIT_DIR/crecsearch-update.timer"
systemctl daemon-reload
systemctl enable --now crecsearch-update.timer
echo "Record search nightly update: every day at $when."
