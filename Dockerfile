# syntax=docker/dockerfile:1
# The website (webapp) for deploy/docker-compose.yml. Build from the repository root.
FROM python:3.13-slim

ENV PYTHONDONTWRITEBYTECODE=1 \
    PYTHONUNBUFFERED=1 \
    PIP_NO_CACHE_DIR=1 \
    PIP_DISABLE_PIP_VERSION_CHECK=1 \
    TEMPLATEMERGE_DATA=/data

# A fixed non-root user; deploy/setup.sh gives the host's data folder to this uid.
RUN groupadd --system --gid 10001 app \
 && useradd --system --uid 10001 --gid app --no-create-home --home-dir /nonexistent \
            --shell /usr/sbin/nologin app

# Zone files, so the TZ that docker-compose.yml passes takes effect (the slim image has none
# and would silently use UTC).
RUN apt-get update \
 && apt-get install -y --no-install-recommends tzdata \
 && rm -rf /var/lib/apt/lists/*

WORKDIR /srv/templatemerge
# Record search: CPU-only torch first (the default wheel bundles ~2 GB of CUDA libraries the
# server can't use), then the pinned set, then the pinned embedding library.
COPY deploy/requirements.lock deploy/requirements-search.txt ./
RUN pip install torch --index-url https://download.pytorch.org/whl/cpu \
 && pip install -r requirements.lock -r requirements-search.txt
# The three folders (.dockerignore lets in only each one's pyproject.toml, README.md and src/).
COPY templatemerge ./templatemerge
COPY crecsearch ./crecsearch
COPY webapp ./webapp
# Installs the three packages, crecsearch with its "embed" extra, in one command so webapp's
# templatemerge and crecsearch requirements are met by these folders (everything else is
# already there, so pip only adds the packages themselves). The two -c files hold pip to the
# pinned versions: without them, a requirement the earlier step missed would be installed at
# whatever version is newest on the day of the build.
RUN pip install -c requirements.lock -c requirements-search.txt "./templatemerge[files]" "./crecsearch[embed]" ./webapp \
 && mkdir -m 700 /data && chown app:app /data

# The embedding model is downloaded now, at build time, so the site and the nightly indexer
# never fetch it at run time. MODEL_ID must be the index's model (crecsearch/src/crecsearch/config.py
# DEFAULTS["model"]); build with --build-arg MODEL_ID=... if the index uses another.
# MODEL_REVISION must be the index's model_revision setting (empty: the latest); pin both
# together (crecsearch config set model_revision HASH on the Mac, and this build argument).
# If the download fails the build still succeeds, without the model: fetch-model.py prints one
# WARNING line and Record search then says "Search model not installed". A token for a gated
# model comes only as the BuildKit secret "hf_token" (deploy/build-image.sh passes HF_TOKEN from
# the server's .env), so it is in no image layer.
ARG MODEL_ID=google/embeddinggemma-2
ARG MODEL_REVISION=
ENV HF_HOME=/srv/models
COPY deploy/fetch-model.py ./deploy/
RUN --mount=type=secret,id=hf_token,required=false python deploy/fetch-model.py "$MODEL_ID" --revision "$MODEL_REVISION" \
 && mkdir -p /srv/models && chmod -R a+rX /srv/models
ENV HF_HUB_OFFLINE=1

USER app
EXPOSE 8000

# Exactly ONE worker: the sign-in rate limiter, the per-batch locks and the RunManager that
# tracks check/build runs all live in this process's memory, so a second worker would get its
# own copies (separate rate limits, two builds of one batch at once, "failed" status pages).
# --no-proxy-headers: uvicorn must not rewrite the client address from X-Forwarded-For; the
# app does that itself, believing the header only from TEMPLATEMERGE_TRUSTED_PROXIES (Caddy).
CMD ["uvicorn", "--factory", "webapp.asgi:create_app_from_env", "--host", "0.0.0.0", "--port", "8000", "--workers", "1", "--no-proxy-headers", "--no-server-header"]
