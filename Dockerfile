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
COPY deploy/requirements.lock ./requirements.lock
RUN pip install -r requirements.lock
COPY pyproject.toml README.md ./
COPY templatemerge ./templatemerge
COPY webapp ./webapp
RUN pip install --no-deps . \
 && mkdir -m 700 /data && chown app:app /data

USER app
EXPOSE 8000

# Exactly ONE worker: the sign-in rate limiter, the per-batch locks and the RunManager that
# tracks check/build runs all live in this process's memory, so a second worker would get its
# own copies (separate rate limits, two builds of one batch at once, "failed" status pages).
# --no-proxy-headers: uvicorn must not rewrite the client address from X-Forwarded-For; the
# app does that itself, believing the header only from TEMPLATEMERGE_TRUSTED_PROXIES (Caddy).
CMD ["uvicorn", "--factory", "webapp.asgi:create_app_from_env", "--host", "0.0.0.0", "--port", "8000", "--workers", "1", "--no-proxy-headers", "--no-server-header"]
