"""Entry point for uvicorn in the container (see Dockerfile):

    uvicorn --factory webapp.asgi:create_app_from_env

Reads the data directory from $TEMPLATEMERGE_DATA (default ./data), the server secret from
$TEMPLATEMERGE_SECRET and the trusted proxies from $TEMPLATEMERGE_TRUSTED_PROXIES.
"""
from __future__ import annotations

import os
from pathlib import Path

from fastapi import FastAPI

from webapp import auth
from webapp.app import create_app
from webapp.cli import DATA_ENV


def create_app_from_env() -> FastAPI:
    secret = auth.server_secret()  # refuse before touching the data directory
    return create_app(Path(os.environ.get(DATA_ENV, "data")), secret=secret)
