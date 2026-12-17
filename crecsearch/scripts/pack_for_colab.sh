#!/usr/bin/env bash
# Pack the Record index and this project's code for embedding on Google Colab.
#
#   crecsearch/scripts/pack_for_colab.sh [--home DIR] [--force] DEST_FOLDER
#
# DEST_FOLDER: where the files go, e.g. a folder in your Google Drive for desktop
# ("~/Library/CloudStorage/GoogleDrive-you@example.com/My Drive/CRECSearch-colab"), or
# ~/Desktop/CRECSearch-colab to upload to Drive by browser afterwards.
#
# Writes there: crecsearch-code.tar.gz (git archive of HEAD), CRECSearch.tar (the index home,
# raw files included), SHA256SUMS, and mac-settings.txt (this Mac's GPU settings, put back by
# crecsearch/scripts/unpack_from_colab.sh). Refuses while an index run is going. Warns, and needs --force,
# when downloads are not finished. Then marks the index here as moved (a MOVED file), so no
# crecsearch run changes it until the Colab copy comes back: only one copy is worked on at a time.
#
# Runs on macOS's own bash 3.2. CRECSEARCH (optional) is the crecsearch command to run,
# default: this project's .venv/bin/python -m crecsearch.
set -euo pipefail

usage() { echo "Usage: $0 [--home DIR] [--force] DEST_FOLDER" >&2; exit 2; }

REPO="$(cd "$(dirname "$0")/../.." && pwd)"  # the repository (this is crecsearch/scripts/)
HOME_DIR="${CRECSEARCH_HOME:-$HOME/CRECSearch}"
FORCE=0
DEST=""
while [ $# -gt 0 ]; do
  case "$1" in
    --home) [ $# -ge 2 ] || usage; HOME_DIR="$2"; shift 2 ;;
    --force) FORCE=1; shift ;;
    -h|--help) sed -n '2,17p' "$0"; exit 0 ;;
    -*) usage ;;
    *) [ -z "$DEST" ] || usage; DEST="$1"; shift ;;
  esac
done
[ -n "$DEST" ] || usage

if [ -n "${CRECSEARCH:-}" ]; then
  read -r -a CS <<< "$CRECSEARCH"
else
  CS=("$REPO/.venv/bin/python" -m crecsearch)
fi

die() { echo "ERROR: $*" >&2; exit 1; }

[ -d "$HOME_DIR" ] || die "No index folder at $HOME_DIR."
HOME_DIR="$(cd "$HOME_DIR" && pwd)"
[ -f "$HOME_DIR/record.db" ] || die "No Record index in $HOME_DIR (record.db is missing)."
[ ! -L "$HOME_DIR/raw" ] || die "$HOME_DIR/raw is a link (a rebuild is under way); finish it first."

# ---- 1. not running, downloads finished ----------------------------------------------------
read_status() {
  STATUS="$("${CS[@]}" status --home "$HOME_DIR")" || die "crecsearch status failed (see above)."
}
read_status
echo "$STATUS"
echo
case "$STATUS" in
  *"Nothing indexed yet"*) die "Nothing indexed yet in $HOME_DIR." ;;
esac
check_not_running() {
  if printf '%s\n' "$STATUS" | grep '^Run: running' >/dev/null; then
    die "An index run is going. Run: ${CS[*]} pause --home \"$HOME_DIR\"
then wait until it prints \"Paused\" (crecsearch status says \"Run: not running\") and run this again."
  fi
}
check_not_running
INDEX_LINE="$(printf '%s\n' "$STATUS" | sed -n 's/^Index: //p')"
[ "$INDEX_LINE" = "$HOME_DIR" ] || die "crecsearch status reports $INDEX_LINE, not $HOME_DIR (a rebuild folder?); finish the rebuild first."

# Sum the per-decade lines "SOURCE 1990s: listed N, downloaded N, indexed N, failed N".
COUNTS="$(printf '%s\n' "$STATUS" | awk '
  /: listed [0-9]+, downloaded [0-9]+, indexed [0-9]+, failed [0-9]+$/ {
    n = split($0, a, /[ ,]+/)
    for (i = 1; i < n; i++) {
      if (a[i] == "listed") l += a[i+1]; if (a[i] == "downloaded") d += a[i+1]
      if (a[i] == "indexed") x += a[i+1]; if (a[i] == "failed") f += a[i+1]
    }
  }
  END { printf "%d %d %d %d\n", l, d, x, f }')"
read -r LISTED DOWNLOADED INDEXED FAILED <<< "$COUNTS"
echo "Units: $LISTED still to download, $DOWNLOADED downloaded and waiting to be embedded, $INDEXED indexed, $FAILED failed."
if [ "$LISTED" -gt 0 ]; then
  echo "WARNING: $LISTED unit(s) are not downloaded yet. Colab only embeds; those stay for the Mac" >&2
  echo "         after the copy comes back. Let the downloads finish first (crecsearch index" >&2
  echo "         --only download), or run this again with --force to pack anyway." >&2
  [ "$FORCE" = 1 ] || exit 1
fi
if [ "$FAILED" -gt 0 ]; then
  echo "Note: $FAILED unit(s) failed; crecsearch index --retry-failed retries them later (on the Mac)."
fi
[ "$DOWNLOADED" -gt 0 ] || echo "Note: nothing is waiting to be embedded; Colab would have nothing to do."

# ---- 2. lock this copy --------------------------------------------------------------------
MOVED="$HOME_DIR/MOVED"
if [ -f "$MOVED" ]; then
  echo "Note: this index was already packed ($(cat "$MOVED")); packing it again (it is unchanged since)."
fi
PREV_MOVED=""
[ -f "$MOVED" ] && PREV_MOVED="$(cat "$MOVED")"
STAMP="$(date '+%Y-%m-%d %H:%M')"
echo "packed for Colab on $STAMP to $DEST" > "$MOVED"
cleanup() {
  if [ -n "$PREV_MOVED" ]; then echo "$PREV_MOVED" > "$MOVED"; else rm -f "$MOVED"; fi
  rm -f "$DEST/crecsearch-code.tar.gz.tmp" "$DEST/CRECSearch.tar.tmp" "$DEST/SHA256SUMS.tmp" "$DEST/mac-settings.txt.tmp"
  echo "Packing stopped; the index on this Mac is unlocked again (not marked as moved)." >&2
}
trap cleanup EXIT
# (a run started between the check and the lock: check again now that none can start)
read_status
check_not_running

# ---- 3. space ------------------------------------------------------------------------------
mkdir -p "$DEST"
DEST="$(cd "$DEST" && pwd)"
case "$DEST/" in "$HOME_DIR/"*) die "DEST_FOLDER must not be inside the index folder." ;; esac
NEED_KB="$(du -sk "$HOME_DIR" | awk '{print $1}')"
FREE_KB="$(df -Pk "$DEST" | awk 'NR==2 {print $4}')"
if [ "$FREE_KB" -lt $((NEED_KB + NEED_KB / 20 + 1048576)) ]; then
  die "$DEST has $((FREE_KB / 1048576)) GB free; the index needs about $((NEED_KB / 1048576 + 1)) GB plus room to spare."
fi

# ---- 4. code ------------------------------------------------------------------------------
if [ -n "$(git -C "$REPO" status --porcelain --untracked-files=no)" ]; then
  echo "Note: the project has uncommitted changes; only the last commit (HEAD) is packed."
fi
COMMIT="$(git -C "$REPO" rev-parse --short HEAD)"
git -C "$REPO" archive --format=tar.gz -o "$DEST/crecsearch-code.tar.gz.tmp" HEAD
if tar -tzf "$DEST/crecsearch-code.tar.gz.tmp" | grep -E '(^|/)(\.venv|\.env|govinfo_key)(/|$)' >/dev/null; then
  die "The code archive would contain .venv, .env or govinfo_key; refusing."
fi
mv -f "$DEST/crecsearch-code.tar.gz.tmp" "$DEST/crecsearch-code.tar.gz"

# ---- 5. index home --------------------------------------------------------------------------
# Plain tar, no compression: the raw files (most of the bytes) are gzipped already, so gzip
# would save little and cost an hour of one Mac core here and again on Colab; vectors/*.npy are
# int8 numbers that barely compress either. The run's own files never travel; neither does
# anything outside the index folder (the govinfo key lives in ~/.config, never in the index).
echo "Writing CRECSearch.tar ($((NEED_KB / 1048576)) GB or so; this takes a while)..."
TAR_FLAGS=()
if tar --version 2>/dev/null | grep -q bsdtar; then TAR_FLAGS=(--no-mac-metadata); fi
export COPYFILE_DISABLE=1  # no ._ AppleDouble files
tar -cf "$DEST/CRECSearch.tar.tmp" ${TAR_FLAGS[@]+"${TAR_FLAGS[@]}"} \
  --exclude ./RUNNING --exclude ./PAUSE --exclude ./.writer.lock --exclude ./MOVED \
  --exclude govinfo_key -C "$HOME_DIR" .
mv -f "$DEST/CRECSearch.tar.tmp" "$DEST/CRECSearch.tar"

# ---- 6. Mac settings, checksums ----------------------------------------------------------------
CONFIG="$("${CS[@]}" config --home "$HOME_DIR")" || die "crecsearch config failed."
for name in embed_batch embed_clear_every embed_dtype prepare_processes embed_tokens; do
  printf '%s\n' "$CONFIG" | awk -v n="$name" '$1 == n && $2 == "=" {print n "=" $3}'
done > "$DEST/mac-settings.txt.tmp"
mv -f "$DEST/mac-settings.txt.tmp" "$DEST/mac-settings.txt"

if command -v shasum >/dev/null 2>&1; then SHA=(shasum -a 256); else SHA=(sha256sum); fi
echo "Computing SHA-256 checksums..."
( cd "$DEST" && "${SHA[@]}" crecsearch-code.tar.gz CRECSearch.tar ) > "$DEST/SHA256SUMS.tmp"
mv -f "$DEST/SHA256SUMS.tmp" "$DEST/SHA256SUMS"

trap - EXIT
size() { du -h "$1" | awk '{print $1}'; }
cat <<EOF

Packed (code at commit $COMMIT) into $DEST:
  crecsearch-code.tar.gz  $(size "$DEST/crecsearch-code.tar.gz")
  CRECSearch.tar          $(size "$DEST/CRECSearch.tar")
  SHA256SUMS, mac-settings.txt

The index here ($HOME_DIR) is now marked as moved: crecsearch index, update and sync refuse to
change it until crecsearch/scripts/unpack_from_colab.sh brings the Colab copy back.

Next:
  1. If DEST is not in your Google Drive folder, upload the four files to one Drive folder
     (drive.google.com > New > Folder upload). Wait until Google Drive says the upload is done.
  2. Open crecsearch/notebooks/crecsearch_colab_embed.ipynb in Colab (File > Upload notebook), choose
     Runtime > Change runtime type > A100 GPU, put the Drive folder's path in DRIVE_FOLDER in
     the first cell, and run the cells in order.
  3. When it finishes, run on this Mac:
       crecsearch/scripts/unpack_from_colab.sh "<the Drive folder as seen on this Mac>"
EOF
