#!/usr/bin/env bash
# Import and index the OCR'd Globe pages on Colab, from Google Drive. Paste into a Colab terminal
# (Google Drive connected first):
#
#   curl -fsSL https://raw.githubusercontent.com/Celsian4/outreach_automation/main/crecsearch/scripts/colab_globe_index.sh -o /content/globe_index.sh && bash /content/globe_index.sh
#
# One command for everything: run it on a CPU runtime to import, then again on an L4 to embed
# (or only on the L4, which does both). It runs inside tmux, so closing the tab doesn't stop
# it; the same command shows it again, and after a disconnect carries on from the last copy
# saved to Drive. Ctrl+B then D leaves it running and gives the terminal back.
#
# With OCR=1 in front of the last `bash`, it also reads the PDFs first (PaddleOCR-VL), then indexes
# them, all on one L4: put the PDFs in globe-added/pdfs on Drive, named like
# congress-37-session-2-part-2.pdf. The finished index is globe-added/index/CRECSearch-final.tar.
# Pages already read are kept, so after a disconnect the same command carries on. (The notebook
# notebooks/globe_ocr_index_colab.ipynb runs this same script, as `foreground`.) Its settings:
# TRIAL [/content/drive/MyDrive/globe-added], SAVE [TRIAL/index], COPIES [2 of the reader at once],
# ENVS [/content/drive/MyDrive/globe-ocr-trial/envs: the saved OCR software], SERVER_CONFIG.
#
# Settings (environment variables, defaults in brackets): TRIAL [/content/drive/MyDrive/globe-ocr-trial,
# holding out/ and pdfs/], SAVE [/content/drive/MyDrive/globe-index], CHUNK_MINUTES [60: a copy goes
# to Drive this often], READERS [32 page files read at once], ALLOW_MISSING [1: import PDFs with
# pages missing too], BRANCH [main], CODE [/content/crecsearch-code],
# HOME_DIR [/content/CRECSearch-globe-ocr], HF_TOKEN.
set -u
BRANCH=${BRANCH:-main}
CODE=${CODE:-/content/crecsearch-code}
SESSION=globe-index
LOG=${LOG:-/content/globe-index.log}

OCR=${OCR:-}
if [ -n "$OCR" ]; then
  export TRIAL=${TRIAL:-/content/drive/MyDrive/globe-added}
  export SAVE=${SAVE:-$TRIAL/index} HOME_DIR=${HOME_DIR:-/content/CRECSearch-globe-added}
fi

read_pages() {
  local scripts=$CODE/crecsearch/scripts left ok=0
  python "$scripts/globe_index_colab.py" --check || return 1
  mkdir -p "$TRIAL/out"
  left=$(python "$scripts/ocr_pdfs.py" --engine paddle --pdfs "$TRIAL/pdfs" --out "$TRIAL/out" --left) || return 1
  [ "$left" = 0 ] && { echo "Every page has been read already."; return 0; }
  nvidia-smi >/dev/null 2>&1 || { echo "Reading $left pages needs a GPU: choose Runtime > Change runtime type > L4."; return 1; }
  echo "Reading $left pages ..."
  export PDFS=$TRIAL/pdfs OUT=$TRIAL/out ENVS=${ENVS:-/content/drive/MyDrive/globe-ocr-trial/envs}
  (cd "$scripts" && bash "$scripts/colab_globe_ocr.sh" run "${COPIES:-2}") || ok=1
  (cd "$scripts" && bash "$scripts/colab_globe_ocr.sh" stop-server)  # the embedding needs the GPU's memory
  if [ "$ok" != 0 ] && [ "${ALLOW_MISSING:-}" != 1 ]; then
    echo "Not every page was read, so nothing was indexed. Run the same command again to try the rest,"
    echo "or with ALLOW_MISSING=1 in front to index without them."
    return 1
  fi
}

get_code() {
  echo "Getting the code ($BRANCH) ..."
  rm -rf "$CODE.part" && mkdir -p "$CODE.part" &&
    (set -o pipefail
     curl -fsSL "https://codeload.github.com/Celsian4/outreach_automation/tar.gz/refs/heads/$BRANCH" |
       tar -xz --strip-components=1 -C "$CODE.part") && rm -rf "$CODE" && mv "$CODE.part" "$CODE" ||
    { echo "Could not get the code from GitHub."; return 1; }
  python -m pip install -q httpx pypdf truststore "pypdfium2>=4.30" tqdm || return 1
}

work() {
  get_code || return 1
  if [ -n "$OCR" ]; then read_pages || return 1; fi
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

if [ "${1:-}" = check ]; then  # only the PDFs' names and pages; no GPU needed
  get_code && python "$CODE/crecsearch/scripts/globe_index_colab.py" --check
  exit $?
fi
if [ "${1:-}" = foreground ]; then  # from a notebook cell, which has no use for tmux
  shift
  work "$@"
  exit $?
fi

if ! command -v tmux >/dev/null; then
  apt-get install -y -q tmux >/dev/null 2>&1 || { apt-get update -q >/dev/null 2>&1; apt-get install -y -q tmux >/dev/null; }
fi
if tmux has-session -t "=$SESSION" 2>/dev/null; then
  if pgrep -f 'globe_index_colab.py|colab_globe_ocr.sh|globe_index.sh inside' >/dev/null &&
     ! tmux capture-pane -p -t "=$SESSION:" | grep -q "This window stays open"; then echo "Already running; showing it."
  else tmux kill-session -t "=$SESSION"; fi  # finished or stopped: start afresh
fi
if ! tmux has-session -t "=$SESSION" 2>/dev/null; then
  pass=()  # (a tmux server already running wouldn't pass these on by itself)
  for v in OCR COPIES ENVS SERVER_CONFIG TRIAL SAVE CHUNK_MINUTES READERS ALLOW_MISSING BRANCH CODE HOME_DIR HF_TOKEN ENGINE MODEL_REVISION PATH LD_LIBRARY_PATH; do
    [ -n "${!v:-}" ] && pass+=("$v=${!v}")
  done
  tmux new-session -d -s "$SESSION" env "${pass[@]}" bash "$(readlink -f "$0")" inside "$@"
  tmux pipe-pane -t "$SESSION" -o "cat >> '$LOG'"
fi
if [ -n "${NO_ATTACH:-}" ]; then echo "Running in tmux session $SESSION."
elif [ -n "${TMUX:-}" ]; then tmux switch-client -t "=$SESSION"  # (Colab's own terminal is a tmux too)
else tmux attach -t "=$SESSION"; fi
