"""PDF workers for the pdfpool tests. They run in spawned processes, which find a function by
its module's import name, so they live here and not in a test file."""
from __future__ import annotations

import os
import time
from pathlib import Path

from crecsearch import pdfpool

MARKER = "CRECSEARCH_TEST_PDF_MARKER"


def slow_worker(data: bytes) -> tuple[int, str]:
    """Says it started (a file named by the environment), then works for a minute."""
    Path(os.environ[MARKER]).write_text(str(os.getpid()))
    time.sleep(60)
    return os.getpid(), ""


def crashing_worker(data: bytes) -> tuple[int, str]:
    """Dies (as a segfault or the OOM killer would) on b"crash"; else the real worker."""
    if data == b"crash":
        os._exit(1)
    return pdfpool.pdftext.worker_text(data)
