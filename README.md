# Amicus outreach tools

Three folders, each a Python package with its own code (`src/`), tests, scripts and docs:

| Folder | What it is | Guide |
|---|---|---|
| [`templatemerge/`](templatemerge/) | Builds ready-to-send Outlook `.oft`/`.msg` emails from a template and a spreadsheet (never sends). | [templatemerge/README.md](templatemerge/README.md) |
| [`crecsearch/`](crecsearch/) | Topic search of the Congressional Record: builds an index (on the Mac) and searches it. | [crecsearch/README.md](crecsearch/README.md) |
| [`webapp/`](webapp/) | The private website that runs both behind a sign-in. | [docs/web-setup.md](docs/web-setup.md) |

`templatemerge` and `crecsearch` stand alone: neither imports anything from the other folders
(their `test_boundary.py` checks this). `webapp` uses both.

Shared, at the root: `deploy/`, `Dockerfile` and `.dockerignore` (the server image holds all
three), `docs/web-setup.md` (server setup) and `docs/build-decisions.md` (rulings for all three).

## Branches

`main` is the working branch. Cut every new branch from it and open the pull request into it;
the tests run on each pull request. `feature/templatemerge`, the working branch until
2026-12-29, gets no new work.

## Install and test

```
python -m venv .venv
source .venv/bin/activate          # Windows: .venv\Scripts\activate
python -m pip install -r requirements-dev.txt
python -m pytest                   # all three folders' tests
```

Each folder also installs and tests on its own, e.g. `cd crecsearch && pip install -e ".[dev]"
&& python -m pytest`. Real index builds need the embedding model too:
`pip install -e "./crecsearch[embed]"`.

The commands are unchanged: `templatemerge`, `crecsearch` (or `python -m crecsearch`) and
`python -m webapp.cli`.
