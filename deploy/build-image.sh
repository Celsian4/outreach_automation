#!/usr/bin/env bash
set -euo pipefail
# Builds the website image; called by setup.sh and update.sh (as root). An optional Hugging
# Face token for a gated search model (a line HF_TOKEN=... in /opt/templatemerge/.env) reaches
# the model download as a BuildKit secret: a root-only file that exists only while the build
# runs. It is never a build argument and never in an image layer, and nothing prints it.

BASE=/opt/templatemerge
ENV_FILE="$BASE/.env"

token_file=$(mktemp "$BASE/.hf_token.XXXXXX")  # mode 600, owned by root
trap 'rm -f "$token_file"' EXIT
{ grep '^HF_TOKEN=' "$ENV_FILE" || true; } | tail -n 1 | cut -d= -f2- | tr -d '[:space:]' > "$token_file"
TEMPLATEMERGE_HF_TOKEN_FILE="$token_file" "$BASE/compose.sh" build --pull
