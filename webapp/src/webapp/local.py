"""Start the Record search site on this computer:

    python -m webapp.local

It serves the search page at http://127.0.0.1:8766/record to this computer's own browser only,
with no sign-in, and opens it. The index folder is only read, except that a correction of
misread text is written into its passage. Settings, past searches, the record of corrections and
page images are kept in a folder of their own beside it (``~/CRECSearch-site`` by default).
"""
from __future__ import annotations

import argparse
import secrets
import socket
import sys
import threading
from pathlib import Path

from .app import create_app

DEFAULT_INDEX = "~/CRECSearch"
DEFAULT_PORT = 8766
HOST = "127.0.0.1"


def _port_taken(port: int) -> bool:
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as probe:
        probe.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 1)
        try:
            probe.bind((HOST, port))
        except OSError:
            return True
    return False


def main(argv=None, *, serve=None, open_browser=None) -> int:
    parser = argparse.ArgumentParser(
        prog="python -m webapp.local",
        description="Start the Record search site on this computer (http://127.0.0.1:8766/record).")
    parser.add_argument("--index", metavar="DIR", default=DEFAULT_INDEX,
                        help="the index folder; only corrections change it (default: %(default)s)")
    parser.add_argument("--data", metavar="DIR", default=None,
                        help="where settings, past searches, corrections and page images are kept "
                             "(default: the index folder's name with -site added)")
    parser.add_argument("--port", metavar="N", type=int, default=DEFAULT_PORT,
                        help="the port to answer on (default: %(default)s)")
    parser.add_argument("--no-browser", action="store_true", help="don't open the page in the browser")
    args = parser.parse_args(argv)

    index = Path(args.index).expanduser().resolve()
    data = Path(args.data).expanduser().resolve() if args.data else index.with_name(index.name + "-site")
    if data == index or index in data.parents:
        print(f"The site's own folder ({data}) is inside the index folder ({index}). "
              "Nothing may be written there: choose another folder with --data.", file=sys.stderr)
        return 2
    if _port_taken(args.port):
        print(f"Port {args.port} is in use. Is the site already running? Try --port.", file=sys.stderr)
        return 1

    app = create_app(data, secret=secrets.token_urlsafe(32), record_home=index, local=True, warm=True)
    url = f"http://{HOST}:{args.port}/record"
    print(f"Record search is running at {url} (Ctrl-C stops it).", flush=True)
    if not args.no_browser:
        if serve is not None:  # a test's stand-in returns at once: no waiting for the server
            (open_browser or _open)(url)
        else:
            timer = threading.Timer(1.0, open_browser or _open, [url])
            timer.daemon = True
            timer.start()
    try:
        (serve or _serve)(app, host=HOST, port=args.port, log_level="warning")
    except OSError:
        print(f"Port {args.port} is in use. Is the site already running? Try --port.", file=sys.stderr)
        return 1
    except KeyboardInterrupt:
        pass
    return 0


def _serve(app, **options) -> None:
    import uvicorn

    uvicorn.run(app, **options)


def _open(url: str) -> None:
    import webbrowser

    webbrowser.open(url)


if __name__ == "__main__":
    raise SystemExit(main())
