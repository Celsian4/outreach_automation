"""Image build step: download the Record search model into the image, or warn and go on.

    python deploy/fetch-model.py MODEL_ID [--revision REV] [--token-file /run/secrets/hf_token]

Run by the Dockerfile with HF_HOME set. A Hugging Face token (for a gated model) is read from
the BuildKit secret file, never from a build argument, so it is in no image layer. If the
download fails for any reason the website image is still built, without the model: this
prints one warning line and exits 0, and the Record search page and the nightly update then
say "Search model not installed". The token is never printed.
"""
from __future__ import annotations

import argparse
import os
import shutil
import sys
from pathlib import Path

SECRET = "/run/secrets/hf_token"


def _token(path: str) -> str | None:
    try:
        return Path(path).read_text().strip() or None
    except OSError:
        return None


def _reason(exc: BaseException, token: str | None) -> str:
    text = " ".join(str(exc).split())[:200]
    if token:
        text = text.replace(token, "***")
    return f"{type(exc).__name__}: {text}" if text else type(exc).__name__


def _remove_partial(model_id: str) -> None:
    """Delete a half-finished download so it can't look like an installed model."""
    home = os.environ.get("HF_HOME")
    if home:
        shutil.rmtree(Path(home) / "hub" / ("models--" + model_id.replace("/", "--")),
                      ignore_errors=True)


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("model_id")
    parser.add_argument("--revision", default="", help="commit hash to pin (empty: the latest)")
    parser.add_argument("--token-file", default=SECRET)
    args = parser.parse_args(argv)
    token = _token(args.token_file)
    try:
        from sentence_transformers import SentenceTransformer
        extra = {"revision": args.revision} if args.revision else {}
        SentenceTransformer(args.model_id, token=token, **extra)
    except Exception as exc:  # any failure: build the site without the model
        _remove_partial(args.model_id)
        print(f"WARNING: the Record search model MODEL_ID={args.model_id} could not be "
              f"downloaded ({_reason(exc, token)}), so the image is built without it and Record "
              "search will say \"Search model not installed\". MODEL_ID must equal "
              "DEFAULTS[\"model\"] in crecsearch/config.py; a gated model needs HF_TOKEN=... in "
              "/opt/templatemerge/.env, then run update.sh (docs/record-search.md, \"Search "
              "model\").", file=sys.stderr)
    return 0


if __name__ == "__main__":
    sys.exit(main())
