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
#   bash colab_globe_ocr.sh stop        # stop the shards (the server keeps running)
#
# Run it from the folder holding ocr_pdfs.py (e.g. /content/drive/MyDrive/globe-ocr-trial).
# Changing N (or PART) between runs is fine on a fresh runtime or after `stop`: the split
# changes, but every page already written is skipped. Never run two splits at once.
# Settings (environment variables, defaults in brackets): PART [1/1], PDFS [pdfs], OUT [out], BATCH [32],
# CONC [64], PAGES [all], PORT [8118], MODEL [PaddleOCR-VL-1.8-0.9B], VP [/content/vp: the
# Paddle client's venv], VS [/content/vs: the server's venv], SERVER_CONFIG [vLLM settings,
# e.g. 'gpu-memory-utilization: 0.6\nmax-num-seqs: 128'], LOGS [/content/globe-ocr-logs].
set -u
PDFS=${PDFS:-pdfs}; OUT=${OUT:-out}; BATCH=${BATCH:-32}; CONC=${CONC:-64}; PAGES=${PAGES:-}
PORT=${PORT:-8118}; MODEL=${MODEL:-PaddleOCR-VL-1.8-0.9B}; VP=${VP:-/content/vp}; VS=${VS:-/content/vs}
LOGS=${LOGS:-/content/globe-ocr-logs}; mkdir -p "$LOGS" "$OUT"
URL="http://127.0.0.1:$PORT/v1"
PAGEARG=(); [ -n "$PAGES" ] && PAGEARG=(--pages "$PAGES")

venv() {  # Colab's Python has no ensurepip
  [ -x "$1/bin/pip" ] && return 0
  echo "Setting up $1 ..."
  python -m venv --without-pip "$1" && curl -sS https://bootstrap.pypa.io/get-pip.py | "$1/bin/python" -q
}

setup() {
  if ! [ -x "$VP/bin/python" ] || ! "$VP/bin/python" -c "import paddleocr, pypdfium2" 2>/dev/null; then
    venv "$VP" || exit 1
    "$VP/bin/pip" install -q paddlepaddle-gpu==3.2.1 -i https://www.paddlepaddle.org.cn/packages/stable/cu126/ || exit 1
    "$VP/bin/pip" install -q -U "paddleocr[doc-parser]>=3.4.0" pypdfium2 pillow tqdm || exit 1
  fi
  # vllm itself, not just paddleocr: a setup that failed halfway must be finished, not skipped
  if ! "$VS/bin/python" -c "from importlib.metadata import version; version('vllm')" 2>/dev/null; then
    venv "$VS" || exit 1
    echo "Installing the server's packages (several minutes) ..."
    "$VS/bin/pip" install -q paddleocr && PATH="$VS/bin:$PATH" paddleocr install_genai_server_deps vllm || exit 1
  fi
}

server_up() { curl -sf "$URL/models" >/dev/null 2>&1; }

server() {  # paddleocr runs its helpers (paddlex) by name: its bin must be on PATH
  server_up && return 0
  echo "Starting the PaddleOCR-VL server (log: $LOGS/server.log) ..."
  if [ -n "${SERVER_CONFIG:-}" ]; then
    printf '%b\n' "$SERVER_CONFIG" > "$LOGS/server-config.yml"
    PATH="$VS/bin:$PATH" nohup paddleocr genai_server --model_name "$MODEL" --backend vllm --port "$PORT" \
      --backend_config "$LOGS/server-config.yml" > "$LOGS/server.log" 2>&1 &
  else
    PATH="$VS/bin:$PATH" nohup paddleocr genai_server --model_name "$MODEL" --backend vllm --port "$PORT" \
      > "$LOGS/server.log" 2>&1 &
  fi
  for _ in $(seq 120); do server_up && { echo "Server is up."; return 0; }; sleep 5; done
  echo "The server didn't come up in 10 minutes; see $LOGS/server.log"; exit 1
}

running() { [ -f "$LOGS/shard-$1.pid" ] && kill -0 "$(cat "$LOGS/shard-$1.pid")" 2>/dev/null; }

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
    if running "$k"; then echo "Shard $k/$TOTAL is already running."; continue; fi
    PYTHONUNBUFFERED=1 nohup "$VP/bin/python" ocr_pdfs.py --engine paddle --pdfs "$PDFS" --out "$OUT" "${PAGEARG[@]}" \
      --paddle-server "$URL" --batch "$BATCH" --paddle-concurrency "$CONC" --shard "$k/$TOTAL" \
      >> "$LOGS/shard-$k.log" 2>&1 &
    echo $! > "$LOGS/shard-$k.pid"
    echo "Started shard $k/$TOTAL (log: $LOGS/shard-$k.log)."
  done
  watch
}

watch() {
  echo "Overall progress (Ctrl+C stops only this bar; the run goes on):"
  "$VP/bin/python" ocr_pdfs.py --engine paddle --pdfs "$PDFS" --out "$OUT" "${PAGEARG[@]}" --watch
  grep -h "FAILED" "$LOGS"/shard-*.log 2>/dev/null | tail -5
}

stop() {
  for f in "$LOGS"/shard-*.pid; do [ -f "$f" ] && kill "$(cat "$f")" 2>/dev/null && rm -f "$f"; done
  echo "Shards stopped; start again to carry on."
}

case "${1:-}" in
  start) start "${2:-}";;
  watch) watch;;
  stop) stop;;
  *) sed -n '2,20p' "$0";;
esac
