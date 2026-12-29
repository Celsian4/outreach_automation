#!/usr/bin/env bash
# The full Globe OCR run on Colab: PaddleOCR-VL through its vLLM server, N copies of ocr_pdfs.py
# splitting the PDFs between them, one overall progress bar. Safe to run again at any time: it
# sets up what a reset runtime lost, starts the server if it isn't answering, starts only the
# shards that aren't running, and every shard skips the pages already written.
#
#   bash colab_globe_ocr.sh start N     # set up if needed, start server + N shards, show progress
#   PART=1/2 bash colab_globe_ocr.sh start 2   # two runtimes sharing the work: this one runs
#                                       # the first half of 4 shards, PART=2/2 on the other the rest
#   bash colab_globe_ocr.sh watch       # just the overall progress bar (Ctrl+C leaves the run going)
#   bash colab_globe_ocr.sh run N       # start, wait until the shards are done, try the pages that
#                                       # failed once more; exit code 0 = every page is written
#   bash colab_globe_ocr.sh stop        # stop the shards (the server keeps running)
#   bash colab_globe_ocr.sh stop-server # stop the server this script started (frees the GPU)
#   bash colab_globe_ocr.sh save        # save the environments now (start does it by itself)
#
# Run it from the folder holding ocr_pdfs.py (e.g. /content/drive/MyDrive/globe-ocr-trial).
# Changing N (or PART) between runs is fine on a fresh runtime or after `stop`: the split
# changes, but every page already written is skipped. Never run two splits at once.
# Setting up: a reset runtime has lost both environments and the models. The first run saves them
# to ENVS (about 10 GB, next to this script on Drive) once pages are coming out, and a later
# runtime unpacks them from there. A copy made by another Python version or for other paths
# isn't used, and a damaged one is dropped: the packages are then installed as usual. The copies
# also keep every page read by the same Paddle version; delete ENVS to get newer ones.
#
# Settings (environment variables, defaults in brackets): PART [1/1], PDFS [pdfs], OUT [out], BATCH [32],
# CONC [64], PAGES [all], PORT [8118], MODEL [PaddleOCR-VL-1.8-0.9B], VP [/content/vp: the
# Paddle client's venv], VS [/content/vs: the server's venv], SERVER_CONFIG [vLLM settings,
# e.g. 'gpu-memory-utilization: 0.6\nmax-num-seqs: 128'], LOGS [/content/globe-ocr-logs],
# ENVS [envs; none = never save or use copies], ENVS_FREE_GB [25: don't save with less free there].
set -u
PDFS=${PDFS:-pdfs}; OUT=${OUT:-out}; BATCH=${BATCH:-32}; CONC=${CONC:-64}; PAGES=${PAGES:-}
PORT=${PORT:-8118}; MODEL=${MODEL:-PaddleOCR-VL-1.8-0.9B}; VP=${VP:-/content/vp}; VS=${VS:-/content/vs}
LOGS=${LOGS:-/content/globe-ocr-logs}; mkdir -p "$LOGS" "$OUT"
URL="http://127.0.0.1:$PORT/v1"
ENVS=${ENVS:-envs}; ENVS_FREE_GB=${ENVS_FREE_GB:-25}
MODELS=${PADDLE_PDX_CACHE_HOME:-$HOME/.paddlex}/official_models
DETACH=$(command -v setsid || true)  # Ctrl+C or a stopped cell must not reach the server or shards
PAGEARG=(); [ -n "$PAGES" ] && PAGEARG=(--pages "$PAGES")

PY=$(python -c 'import sys; print("py%d.%d" % sys.version_info[:2])')

venv() {  # Colab's Python has no ensurepip
  [ -x "$1/bin/pip" ] && "$1/bin/python" -c "" 2>/dev/null && return 0
  python -m venv --without-pip "$1" && curl -sS https://bootstrap.pypa.io/get-pip.py | "$1/bin/python" - -q
}

install() {  # install DIR PACKAGE...: uv (several times faster), else pip
  local dir=$1; shift
  command -v uv >/dev/null || python -m pip install -q uv >/dev/null 2>&1
  if command -v uv >/dev/null; then
    uv pip install -q --python "$dir/bin/python" "$@" && return 0
    echo "uv couldn't install $*; trying pip."
  fi
  "$dir/bin/pip" install -q "$@"
}

client_ready() { "$VP/bin/python" -c "import paddleocr, pypdfium2" 2>/dev/null; }
# vllm itself, not just paddleocr: a setup that failed halfway must be finished, not skipped
server_ready() { "$VS/bin/python" -c "from importlib.metadata import version; version('vllm')" 2>/dev/null; }
models_ready() { [ -n "$(ls -A "$MODELS" 2>/dev/null)" ]; }

client_install() {
  venv "$VP" &&
  "$VP/bin/pip" install -q paddlepaddle-gpu==3.2.1 -i https://www.paddlepaddle.org.cn/packages/stable/cu126/ &&
  install "$VP" "paddleocr[doc-parser]>=3.4.0" pypdfium2 pillow tqdm
}
server_install() {  # what `paddleocr install_genai_server_deps vllm` installs
  venv "$VS" && install "$VS" paddleocr "paddlex[genai-vllm-server]"
}
models_install() { :; }  # Paddle downloads them when first used

# The saved copies: one packed file each, as Drive is very slow with many small files.
folder() { case "$1" in client) echo "$VP";; server) echo "$VS";; models) echo "$MODELS";; esac; }
saved() {  # an environment only works at its own path, with its own Python
  case "$1" in models) echo "$ENVS/models-$MODEL.tar";; *) echo "$ENVS/$1$(folder "$1" | tr / _)-$PY.tar";; esac
}

restore() {
  local dir f how; dir=$(folder "$1"); f=$(saved "$1")
  [ "$ENVS" = none ] && return 1
  if [ -f "$f.zst" ]; then
    command -v zstd >/dev/null || return 1
    f=$f.zst; how="zstd -dcq"
  elif [ -f "$f.gz" ]; then f=$f.gz; how="gzip -dc"
  else return 1; fi
  echo "Unpacking the saved $1 ..."
  rm -rf "$dir.part"; mkdir -p "$dir.part"
  if (set -o pipefail; $how "$f" | tar -C "$dir.part" -xf -) && rm -rf "$dir" && mv "$dir.part" "$dir" &&
     { [ "$1" = models ] || python -m venv --without-pip "$dir"; } && "$1_ready"; then return 0; fi
  echo "The saved copy ($1) can't be used; dropping it."
  rm -rf "$dir.part" "$dir" "$f"
  return 1
}

prepare() {  # client | server | models: there already, else from the saved copy, else installed
  local t=$SECONDS
  "$1_ready" && return 0
  if ! restore "$1"; then
    [ "$1" = models ] || echo "Installing the $1's packages (several minutes) ..."
    "$1_install" || { echo "Setting up the $1 failed."; return 1; }
  fi
  [ "$1" = models ] || echo "The $1 is ready ($((SECONDS - t)) s)."
}

setup() {
  local c m
  command -v zstd >/dev/null || apt-get install -y -q zstd >/dev/null 2>&1
  prepare client & c=$!
  prepare models & m=$!
  prepare server; local s=$?
  wait "$m"; wait "$c" && [ "$s" = 0 ] || exit 1
}

unsaved() {  # the parts with no saved copy yet
  [ "$ENVS" = none ] && return
  for x in client server models; do
    [ -f "$(saved "$x").zst" ] || [ -f "$(saved "$x").gz" ] || echo "$x"
  done
}

save() {
  local x f dir tmp free pack="gzip -1" ext=gz
  [ "$ENVS" = none ] && { echo "ENVS is none: nothing saved."; return; }
  command -v zstd >/dev/null && { pack="zstd -q -1 -T2"; ext=zst; }
  mkdir -p "$ENVS"
  for x in $(unsaved); do
    dir=$(folder "$x"); f=$(saved "$x").$ext; tmp=$f.part-$(hostname)-$$
    "${x}_ready" || { echo "Not set up here yet, so not saved: $x."; continue; }
    free=$(df -Pk "$ENVS" | awk 'NR == 2 { print int($4 / 1048576) }')
    if [ "$free" -lt "$ENVS_FREE_GB" ]; then  # the pages need the room more
      echo "Only $free GB free in $ENVS: not saving the $x."; return
    fi
    echo "Saving the $x to $f ..."
    # its python is a link into this machine, made anew by restore; tar's 1 = a file changed meanwhile
    (set -o pipefail
     { nice -n 19 tar -C "$dir" --exclude='./bin/python*' -cf - . || [ $? = 1 ]; } |
       nice -n 19 $pack > "$tmp") && mv "$tmp" "$f" && echo "Saved the $x." ||
      { rm -f "$tmp"; echo "Saving the $x failed; the next start tries again."; }
  done
}

autosave() {  # once pages come out: by then the models are all there
  for _ in $(seq 240); do
    grep -qs "a page lately" "$LOGS"/shard-*.log && { save; return; }
    sleep 15
  done
  echo "No pages in an hour: nothing saved."
}

server_up() { curl -sf "$URL/models" >/dev/null 2>&1; }

server() {  # paddleocr runs its helpers (paddlex) by name: its bin must be on PATH
  server_up && return 0
  echo "Starting the PaddleOCR-VL server (log: $LOGS/server.log) ..."
  if [ -n "${SERVER_CONFIG:-}" ]; then
    printf '%b\n' "$SERVER_CONFIG" > "$LOGS/server-config.yml"
    PATH="$VS/bin:$PATH" $DETACH nohup paddleocr genai_server --model_name "$MODEL" --backend vllm --port "$PORT" \
      --backend_config "$LOGS/server-config.yml" > "$LOGS/server.log" 2>&1 &
  else
    PATH="$VS/bin:$PATH" $DETACH nohup paddleocr genai_server --model_name "$MODEL" --backend vllm --port "$PORT" \
      > "$LOGS/server.log" 2>&1 &
  fi
  echo $! > "$LOGS/server.pid"
  for _ in $(seq 120); do server_up && { echo "Server is up."; return 0; }; sleep 5; done
  echo "The server didn't come up in 10 minutes; see $LOGS/server.log"; exit 1
}

running() { [ -f "$LOGS/$1.pid" ] && kill -0 "$(cat "$LOGS/$1.pid")" 2>/dev/null; }

start() {
  N=${1:?give the number of copies, e.g. start 2}
  PART=${PART:-1/1}
  case "$PART" in */*) ;; *) echo "PART must look like 1/2"; exit 1;; esac
  P=${PART%/*}; M=${PART#*/}
  if ! [ "$P" -ge 1 ] 2>/dev/null || ! [ "$P" -le "$M" ]; then echo "PART must be K/M with 1 <= K <= M"; exit 1; fi
  TOTAL=$((N * M))
  setup; server
  for j in $(seq "$N"); do
    k=$(( (P - 1) * N + j ))
    if running "shard-$k"; then echo "Shard $k/$TOTAL is already running."; continue; fi
    PYTHONUNBUFFERED=1 $DETACH nohup "$VP/bin/python" ocr_pdfs.py --engine paddle --pdfs "$PDFS" --out "$OUT" "${PAGEARG[@]}" \
      --paddle-server "$URL" --batch "$BATCH" --paddle-concurrency "$CONC" --shard "$k/$TOTAL" \
      >> "$LOGS/shard-$k.log" 2>&1 &
    echo $! > "$LOGS/shard-$k.pid"
    echo "Started shard $k/$TOTAL (log: $LOGS/shard-$k.log)."
  done
  if [ -n "$(unsaved)" ] && ! running save; then
    $DETACH nohup bash "$0" autosave >> "$LOGS/save.log" 2>&1 &
    echo $! > "$LOGS/save.pid"
    echo "The environments will be saved to $ENVS in the background (log: $LOGS/save.log)."
  fi
  [ -n "${NO_WATCH:-}" ] || watch
}

any_running() {
  local f
  for f in "$LOGS"/shard-*.pid; do [ -f "$f" ] && running "$(basename "$f" .pid)" && return 0; done
  return 1
}

run() {
  local left bar try
  for try in 1 2; do
    NO_WATCH=1 start "$1"
    "$VP/bin/python" ocr_pdfs.py --engine paddle --pdfs "$PDFS" --out "$OUT" "${PAGEARG[@]}" --watch &
    bar=$!  # (it ends only when every page is written, so not when some fail)
    while any_running; do sleep 15; done
    kill "$bar" 2>/dev/null; wait "$bar" 2>/dev/null
    left=$("$VP/bin/python" ocr_pdfs.py --engine paddle --pdfs "$PDFS" --out "$OUT" "${PAGEARG[@]}" --left) || return 1
    [ "$left" = 0 ] && { echo; echo "Every page is written."; return 0; }
    echo; echo "$left pages not written$([ "$try" = 1 ] && echo '; trying them once more')."
  done
  grep -h "FAILED" "$LOGS"/shard-*.log 2>/dev/null | tail -5
  echo "$left pages could not be read (logs: $LOGS)."
  return 1
}

stop_server() {
  local pid
  [ -f "$LOGS/server.pid" ] || { echo "No server started by this script."; return 0; }
  pid=$(cat "$LOGS/server.pid")
  if [ -n "$DETACH" ]; then kill -- "-$pid" 2>/dev/null; else kill "$pid" 2>/dev/null; fi
  for _ in $(seq 60); do kill -0 "$pid" 2>/dev/null || break; sleep 1; done
  if kill -0 "$pid" 2>/dev/null; then
    if [ -n "$DETACH" ]; then kill -9 -- "-$pid" 2>/dev/null; else kill -9 "$pid" 2>/dev/null; fi
  fi
  rm -f "$LOGS/server.pid"
  echo "The server is stopped."
}

watch() {
  echo "Overall progress (Ctrl+C, or stopping the cell, stops only this bar; the run goes on):"
  "$VP/bin/python" ocr_pdfs.py --engine paddle --pdfs "$PDFS" --out "$OUT" "${PAGEARG[@]}" --watch &
  local bar=$!
  trap 'kill "$bar" 2>/dev/null' INT TERM  # a stopped notebook cell signals only this script
  wait "$bar"
  trap - INT TERM
  grep -h "FAILED" "$LOGS"/shard-*.log 2>/dev/null | tail -5
}

stop() {
  for f in "$LOGS"/shard-*.pid; do [ -f "$f" ] && kill "$(cat "$f")" 2>/dev/null && rm -f "$f"; done
  echo "Shards stopped; start again to carry on."
}

case "${1:-}" in
  start) start "${2:-}";;
  watch) watch;;
  run) run "${2:?give the number of copies, e.g. run 2}";;
  stop) stop;;
  stop-server) stop_server;;
  save) save;;
  autosave) autosave;;
  *) sed -n '2,/^set -u/p' "$0" | grep '^#';;
esac
