#!/usr/bin/env bash
set -euo pipefail
# Asks once for the api.data.gov key and writes it to /opt/templatemerge/.env; called by
# setup.sh and update.sh (as root). An existing key is kept, and the question is skipped when
# there is no terminal. Press Return to skip it: the site works without the key, only the
# nightly Record update needs it (add GOVINFO_API_KEY=... to the .env later and run update.sh).

ENV_FILE=/opt/templatemerge/.env
if ! grep -q '^GOVINFO_API_KEY=.' "$ENV_FILE"; then
    key=
    if [[ -t 0 ]]; then
        read -r -s -p "api.data.gov key for the nightly Record update (nothing shows; Return to skip): " key || key=
        echo
    fi
    key=$(printf '%s' "$key" | tr -d '[:space:]')
    if [[ $key =~ ^[A-Za-z0-9]+$ ]]; then
        sed -i '/^GOVINFO_API_KEY=/d' "$ENV_FILE"
        echo "GOVINFO_API_KEY=$key" >> "$ENV_FILE"
    elif [[ -n $key ]]; then
        echo "That doesn't look like a key (letters and digits only); skipped." >&2
    fi
fi
grep -q '^GOVINFO_API_KEY=' "$ENV_FILE" || echo "GOVINFO_API_KEY=" >> "$ENV_FILE"
chmod 600 "$ENV_FILE"
