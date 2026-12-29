#!/usr/bin/env bash
# Bring the index embedded on Google Colab back to this Mac.
#
#   crecsearch/scripts/unpack_from_colab.sh [--home DIR] FOLDER
#
# FOLDER holds CRECSearch-final.tar and CRECSearch-final.tar.sha256 (written by the notebook's
# last step), and mac-settings.txt (written by crecsearch/scripts/pack_for_colab.sh): your Google Drive
# for desktop folder, or a folder you downloaded them into.
#
# Checks the SHA-256, moves the index now at ~/CRECSearch aside to
# ~/CRECSearch.before-colab-<date> (never deletes it), unpacks the Colab copy into
# ~/CRECSearch, puts this Mac's embedding settings back and shows crecsearch status.
# CRECSEARCH (optional) is the crecsearch command, default this project's .venv/bin/python -m crecsearch.
set -euo pipefail

usage() { echo "Usage: $0 [--home DIR] FOLDER" >&2; exit 2; }

REPO="$(cd "$(dirname "$0")/../.." && pwd)"  # the repository (this is crecsearch/scripts/)
HOME_DIR="${CRECSEARCH_HOME:-$HOME/CRECSearch}"
SRC=""
while [ $# -gt 0 ]; do
  case "$1" in
    --home) [ $# -ge 2 ] || usage; HOME_DIR="$2"; shift 2 ;;
    -h|--help) sed -n '2,13p' "$0"; exit 0 ;;
    -*) usage ;;
    *) [ -z "$SRC" ] || usage; SRC="$1"; shift ;;
  esac
done
[ -n "$SRC" ] || usage

if [ -n "${CRECSEARCH:-}" ]; then
  read -r -a CS <<< "$CRECSEARCH"
else
  CS=("$REPO/.venv/bin/python" -m crecsearch)
fi
die() { echo "ERROR: $*" >&2; exit 1; }

[ -d "$SRC" ] || die "No folder $SRC."
SRC="$(cd "$SRC" && pwd)"
TAR="$SRC/CRECSearch-final.tar"
[ -f "$TAR" ] || die "No CRECSearch-final.tar in $SRC (has the notebook's last step run, and has Google Drive finished downloading it?)."
[ -f "$TAR.sha256" ] || die "No CRECSearch-final.tar.sha256 in $SRC."

# ---- 1. nothing running on the index here --------------------------------------------------
if [ -e "$HOME_DIR" ]; then
  HOME_DIR="$(cd "$HOME_DIR" && pwd)"
  STATUS="$("${CS[@]}" status --home "$HOME_DIR")" || die "crecsearch status failed (see above)."
  if printf '%s\n' "$STATUS" | grep '^Run: running' >/dev/null; then
    die "An index run is going on $HOME_DIR; that should not happen while the index is on Colab.
Stop it (crecsearch pause --home \"$HOME_DIR\"), wait for \"Paused\", and run this again."
  fi
fi

# ---- 2. checksum -----------------------------------------------------------------------------
echo "Checking the SHA-256 of $TAR (a few minutes for a big file)..."
if command -v shasum >/dev/null 2>&1; then SHA=(shasum -a 256); else SHA=(sha256sum); fi
( cd "$SRC" && "${SHA[@]}" -c CRECSearch-final.tar.sha256 ) \
  || die "CRECSearch-final.tar does not match its checksum: the copy is damaged or not fully downloaded. Nothing was changed."

# ---- 3. space ---------------------------------------------------------------------------------
PARENT="$(dirname "$HOME_DIR")"
mkdir -p "$PARENT"
NEED_KB=$(( $(wc -c < "$TAR") / 1024 ))
FREE_KB="$(df -Pk "$PARENT" | awk 'NR==2 {print $4}')"
if [ "$FREE_KB" -lt $((NEED_KB + NEED_KB / 20 + 1048576)) ]; then
  die "$PARENT has $((FREE_KB / 1048576)) GB free; unpacking needs about $((NEED_KB / 1048576 + 1)) GB plus room to spare (the old index is kept as a backup). Nothing was changed."
fi

# ---- 4. unpack beside, then swap -----------------------------------------------------------------
NEW="$HOME_DIR.from-colab-partial"
rm -rf "$NEW"   # (only ever a leftover of an earlier, interrupted unpack by this script)
mkdir -p "$NEW"
echo "Unpacking into $NEW ..."
tar -xf "$TAR" -C "$NEW"
[ -f "$NEW/record.db" ] || die "The unpacked copy has no record.db; $HOME_DIR was not changed (the partial copy is in $NEW)."

BACKUP=""
if [ -e "$HOME_DIR" ]; then
  BACKUP="$HOME_DIR.before-colab-$(date '+%Y%m%d-%H%M%S')"
  mv "$HOME_DIR" "$BACKUP"
  echo "Moved the old index aside to $BACKUP"
fi
mv "$NEW" "$HOME_DIR"
echo "The Colab copy is now $HOME_DIR"

# ---- 5. this Mac's settings back -------------------------------------------------------------------
if [ -f "$SRC/mac-settings.txt" ]; then
  while IFS='=' read -r name value; do
    case "$name" in embed_batch|embed_clear_every|embed_dtype|prepare_processes|embed_tokens) ;; *) continue ;; esac
    case "$value" in ""|*[!A-Za-z0-9._-]*) continue ;; esac
    "${CS[@]}" config set "$name" "$value" --home "$HOME_DIR"
  done < "$SRC/mac-settings.txt"
else
  echo "WARNING: no mac-settings.txt in $SRC. Put the Mac's embedding settings back by hand:" >&2
  echo "  crecsearch config set embed_batch 8; crecsearch config set embed_clear_every 100" >&2
fi

echo
"${CS[@]}" status --home "$HOME_DIR"
cat <<EOF

Done. Try a search on the Mac (or sync to the server) to check the index works.
EOF
if [ -n "$BACKUP" ]; then
  cat <<EOF
The old index is kept as $BACKUP (still marked as moved, so nothing runs on it).
Once search works, you can delete it to free space (drag it to the Bin in Finder).
EOF
fi
