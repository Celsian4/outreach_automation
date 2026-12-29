#!/usr/bin/env bash
# Import and index the OCR'd Globe pages on Colab, from Google Drive. Paste into a Colab terminal
# (Google Drive connected first):
#
#   curl -fsSL https://raw.githubusercontent.com/Celsian4/outreach_automation/feature/templatemerge/crecsearch/scripts/colab_globe_index.sh -o /content/globe_index.sh && bash /content/globe_index.sh
#
# One command for everything: run it on a CPU runtime to import, then again on an L4 to embed
# (or only on the L4, which does both). It runs inside tmux, so closing the tab doesn't stop
# it; the same command shows it again, and after a disconnect carries on from the last copy
# saved to Drive. Ctrl+B then D leaves it running and gives the terminal back.
#
# Settings (environment variables, defaults in brackets): TRIAL [/content/drive/MyDrive/globe-ocr-trial,
# holding out/ and pdfs/], SAVE [/content/drive/MyDrive/globe-index], CHUNK_MINUTES [60: a copy goes
# to Drive this often], READERS [32 page files read at once], ALLOW_MISSING [1: import PDFs with
# pages missing too], BRANCH [feature/templatemerge], CODE [/content/crecsearch-code],
# HOME_DIR [/content/CRECSearch-globe-ocr], HF_TOKEN.
set -u
BRANCH=${BRANCH:-feature/templatemerge}
CODE=${CODE:-/content/crecsearch-code}
SESSION=globe-index
LOG=${LOG:-/content/globe-index.log}

work() {
  echo "Getting the code ($BRANCH) ..."
  rm -rf "$CODE.part" && mkdir -p "$CODE.part" &&
    (set -o pipefail
     curl -fsSL "https://codeload.github.com/Celsian4/outreach_automation/tar.gz/refs/heads/$BRANCH" |
       tar -xz --strip-components=1 -C "$CODE.part") && rm -rf "$CODE" && mv "$CODE.part" "$CODE" ||
    { echo "Could not get the code from GitHub."; return 1; }
  python -m pip install -q httpx pypdf truststore "pypdfium2>=4.30" tqdm || return 1
  PYTHONUNBUFFERED=1 python "$CODE/crecsearch/scripts/globe_index_colab.py" "$@"
}

if [ "${1:-}" = inside ]; then
  shift
  work "$@"
  code=$?
  [ "$code" = 0 ] || echo "Stopped (exit code $code)."
  echo "This window stays open so you can read it; type exit to close it."
  exec bash
fi

if ! command -v tmux >/dev/null; then
  apt-get install -y -q tmux >/dev/null 2>&1 || { apt-get update -q >/dev/null 2>&1; apt-get install -y -q tmux >/dev/null; }
fi
if tmux has-session -t "=$SESSION" 2>/dev/null; then
  if pgrep -f globe_index_colab.py >/dev/null; then echo "Already running; showing it."
  else tmux kill-session -t "=$SESSION"; fi  # finished or stopped: start afresh
fi
if ! tmux has-session -t "=$SESSION" 2>/dev/null; then
  pass=()  # (a tmux server already running wouldn't pass these on by itself)
  for v in TRIAL SAVE CHUNK_MINUTES READERS ALLOW_MISSING BRANCH CODE HOME_DIR HF_TOKEN ENGINE MODEL_REVISION PATH LD_LIBRARY_PATH; do
    [ -n "${!v:-}" ] && pass+=("$v=${!v}")
  done
  tmux new-session -d -s "$SESSION" env "${pass[@]}" bash "$(readlink -f "$0")" inside "$@"
  tmux pipe-pane -t "$SESSION" -o "cat >> '$LOG'"
fi
if [ -n "${NO_ATTACH:-}" ]; then echo "Running in tmux session $SESSION."
elif [ -n "${TMUX:-}" ]; then tmux switch-client -t "=$SESSION"  # (Colab's own terminal is a tmux too)
else tmux attach -t "=$SESSION"; fi
