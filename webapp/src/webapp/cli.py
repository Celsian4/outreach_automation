"""Server-side account management (the website has no sign-up page).

    python -m webapp.cli [--data DIR] add-user NAME [--no-totp]
    python -m webapp.cli [--data DIR] reset-password NAME
    python -m webapp.cli [--data DIR] set-totp NAME on|off
    python -m webapp.cli [--data DIR] set-correct NAME on|off   (may correct misread text)
    python -m webapp.cli [--data DIR] list-users
    python -m webapp.cli [--data DIR] remove-user NAME   (account, sessions, batches, past searches and projects)
    python -m webapp.cli [--data DIR] cleanup    (expired sessions, batches idle > batch_hours,
                                                  audit log entries older than audit_days)
"""
from __future__ import annotations

import argparse
import getpass
import os
import sys
import time
from pathlib import Path

from webapp import auth, db, history, projects
from webapp.batches import BATCHES, BatchStore

DATA_ENV = "TEMPLATEMERGE_DATA"


def _parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(prog="python -m webapp.cli", description="Manage website accounts.")
    p.add_argument("--data", default=os.environ.get(DATA_ENV, "data"),
                   help=f"site data directory (default: ${DATA_ENV} or ./data)")
    sub = p.add_subparsers(dest="command", required=True)
    a = sub.add_parser("add-user", help="create an account (asks for the password)")
    a.add_argument("name")
    a.add_argument("--no-totp", action="store_true", help="sign in without an authenticator code")
    a.add_argument("--uri-file", help="write the otpauth:// URI to this file (mode 600) "
                   "instead of printing it")
    r = sub.add_parser("reset-password", help="set a new password and sign the user out")
    r.add_argument("name")
    t = sub.add_parser("set-totp", help="turn the authenticator code on (new secret) or off")
    t.add_argument("name")
    t.add_argument("state", choices=["on", "off"])
    t.add_argument("--uri-file", help="write the otpauth:// URI to this file (mode 600) "
                   "instead of printing it")
    k = sub.add_parser("set-correct", help="allow an account to correct misread text on the search site, or stop it")
    k.add_argument("name")
    k.add_argument("state", choices=["on", "off"])
    sub.add_parser("list-users", help="the accounts, and which may correct text")
    d = sub.add_parser("remove-user", help="delete an account, its sessions, its batches, its past searches and its projects")
    d.add_argument("name")
    sub.add_parser("cleanup", help="delete expired sessions, batches idle longer than the "
                   "batch_hours setting and audit log entries older than audit_days")
    return p


def _ask_password() -> str:
    first = getpass.getpass("New password: ")
    second = getpass.getpass("Repeat password: ")
    if first != second:
        raise ValueError("The passwords don't match.")
    return first


def _print_uri(uri: str, uri_file: str | None = None) -> None:
    if uri_file:
        # setup.sh reads the URI from here (and deletes it) to draw the QR code, so the
        # command's output need not be piped, which would turn off the password prompt's TTY.
        path = Path(uri_file)
        path.unlink(missing_ok=True)
        fd = os.open(path, os.O_WRONLY | os.O_CREAT | os.O_EXCL, 0o600)
        with os.fdopen(fd, "w", encoding="utf-8") as f:
            f.write(uri + "\n")
        return
    print("Add this to the authenticator app (or turn it into a QR code):")
    print(uri)


def main(argv: list[str] | None = None) -> int:
    args = _parser().parse_args(argv)
    try:
        auth.server_secret()
    except RuntimeError as e:
        print(f"Refusing to run: {e}", file=sys.stderr)
        return 2
    conn = db.connect(db.db_path(Path(args.data)))
    try:
        if args.command == "add-user":
            uri = auth.add_user(conn, args.name, _ask_password(), totp=not args.no_totp)
            print(f"Added {auth.normalise_username(args.name)}.")
            if uri:
                _print_uri(uri, args.uri_file)
        elif args.command == "reset-password":
            if not auth.user_exists(conn, args.name):
                raise KeyError(auth.normalise_username(args.name))
            auth.reset_password(conn, args.name, _ask_password())
            print(f"Password changed for {auth.normalise_username(args.name)}; their sessions ended.")
        elif args.command == "set-totp":
            uri = auth.set_totp(conn, args.name, args.state == "on")
            print(f"Authenticator code {args.state} for {auth.normalise_username(args.name)}.")
            if uri:
                _print_uri(uri, args.uri_file)
        elif args.command == "set-correct":
            auth.set_correct(conn, args.name, args.state == "on")
            print(f"{auth.normalise_username(args.name)} {'may now' if args.state == 'on' else 'can no longer'} correct text.")
        elif args.command == "list-users":
            for row in conn.execute("SELECT username, can_correct FROM users ORDER BY username"):
                print(row["username"] + (" (may correct text)" if row["can_correct"] else ""))
        elif args.command == "remove-user":
            name = auth.remove_user(conn, args.name)
            batches = BatchStore(Path(args.data) / BATCHES).delete_owner(name)
            searches = history.clear(conn, name)
            kept = projects.Store(Path(args.data) / projects.FILE_NAME).clear(name)
            print(f"Removed {name}: their sessions ended, and {batches} batch(es), {searches} past search(es) and "
                  f"{kept} project(s) were deleted.")
        elif args.command == "cleanup":
            now = time.time()
            removed = auth.cleanup(conn, now=now)
            hours = int(db.get_setting(conn, "batch_hours"))
            batches = BatchStore(Path(args.data) / BATCHES).cleanup(now, hours)
            audit = db.prune_audit(conn, now=now)
            print(f"Removed {removed} expired session(s), {batches} idle batch(es) and "
                  f"{audit} audit log entr{'y' if audit == 1 else 'ies'}.")
    except KeyError as e:
        print(f"No such user: {e.args[0]}", file=sys.stderr)
        return 1
    except ValueError as e:
        print(str(e), file=sys.stderr)
        return 1
    finally:
        conn.close()
    return 0


if __name__ == "__main__":
    sys.exit(main())
