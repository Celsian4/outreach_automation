"""Fake dependencies for crecsearch.cli.main, shared by the CLI and Colab tests."""
from __future__ import annotations

from datetime import date

from crecsearch import cli
from crecsearch.testing import corpus
from crecsearch.testing.fakes import FakeEmbedder


TODAY = date(2021, 12, 31)


class Env:
    """Fake dependencies for cli.main: corpus transport, fake embedder, recording runner."""

    def __init__(self, tmp_path, *, key="k", transport=None, platform="linux", env=None):
        self.home = tmp_path / "home"
        self.transport = transport if transport is not None else corpus.transport()
        self.commands: list[list[str]] = []
        self.execs: list[tuple[list[str], dict]] = []
        self.answers: list[str] = []
        self.lines: list = []  # what a search session reads, one per prompt; then end of input
        self.embedders = 0
        self.captured: list[list[str]] = []
        self.free_kb = 100 * 1024 * 1024  # the server's free space (df), 100 GiB
        self.stats = "Total transferred file size: 1,234 bytes"  # rsync --dry-run --stats
        env = {"GOVINFO_API_KEY": key} if env is None and key else (env or {})
        self.deps = cli.Deps(
            env=env, registry=corpus.registry(), platform=platform, today=lambda: TODAY,
            run=self._run, make_client=lambda k, share: corpus.client(self.transport),
            make_embedder=self._embedder, execv=lambda argv, env: self.execs.append((argv, env)),
            ask=self._ask, capture=self._capture, read_line=self._read_line)
        self.prompts: list[str] = []

    def _ask(self, prompt):
        self.prompts.append(prompt)
        return self.answers.pop(0) if self.answers else ""

    def _read_line(self, prompt):
        self.prompts.append(prompt)
        if not self.lines:
            raise EOFError
        line = self.lines.pop(0)
        if isinstance(line, BaseException):
            raise line
        return line() if callable(line) else line

    def _run(self, argv):
        self.commands.append(list(argv))
        return 0

    def _capture(self, argv):
        self.captured.append(list(argv))
        if argv[0] == "ssh":
            if self.free_kb is None:
                return 255, ""
            return 0, ("Filesystem     1024-blocks     Used Available Capacity Mounted on\n"
                       f"/dev/sda1         41000000 20000000 {self.free_kb}      50% /\n")
        return 0, f"Number of files: 7\n{self.stats}\nTotal bytes sent: 99\n"

    def _embedder(self, cfg):
        self.embedders += 1
        return FakeEmbedder(8)

    def __call__(self, *args, home=True):
        argv = list(args) + (["--home", str(self.home)] if home else [])
        return cli.main(argv, self.deps)
