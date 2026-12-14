#!/usr/bin/env bash
set -euo pipefail
# Installs the Record search's nightly timer; called by setup.sh and update.sh (as root).
# The run time is the site's "update_hour" setting (default 3), read once from the running
# site; if the site isn't answering, the hour is 3. Changing the setting later means running
# update.sh again.

BASE=/opt/templatemerge
COMPOSE="$BASE/compose.sh"

hour=$("$COMPOSE" exec -T app python -c '
import os
from pathlib import Path
from webapp import db
conn = db.connect(db.db_path(Path(os.environ["TEMPLATEMERGE_DATA"])))
print(db.get_setting(conn, "update_hour"))
' 2>/dev/null | tr -d '[:space:]') || hour=3
[[ $hour =~ ^([0-9]|1[0-9]|2[0-3])$ ]] || hour=3

install -m 644 "$BASE/src/deploy/crecsearch-update.service" /etc/systemd/system/
sed "s/^OnCalendar=.*/OnCalendar=*-*-* $(printf '%02d' "$hour"):00/" \
    "$BASE/src/deploy/crecsearch-update.timer" > /etc/systemd/system/crecsearch-update.timer
chmod 644 /etc/systemd/system/crecsearch-update.timer
systemctl daemon-reload
systemctl enable --now crecsearch-update.timer
echo "Record search nightly update: every day at $(printf '%02d' "$hour"):00."
