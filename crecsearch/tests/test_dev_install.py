"""`pip install -e "./crecsearch[dev]"` must bring every library the tests import at the top."""
from __future__ import annotations

import ast
import re
import sys
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]
#: Import name -> the name it is installed under, where the two differ.
INSTALLED_AS = {"PIL": "pillow"}


def _declared() -> set[str]:
    tomllib = pytest.importorskip("tomllib")  # Python 3.11+
    project = tomllib.loads((ROOT / "pyproject.toml").read_text(encoding="utf-8"))["project"]
    wanted = project["dependencies"] + project["optional-dependencies"]["dev"]
    return {re.split(r"[\s<>=!~\[;]", item, maxsplit=1)[0].lower() for item in wanted}


def test_dev_extra_covers_the_tests_top_level_imports():
    declared = _declared()
    missing = set()
    for path in sorted((ROOT / "tests").glob("test_*.py")):
        for node in ast.parse(path.read_text(encoding="utf-8")).body:
            names = []
            if isinstance(node, ast.Import):
                names = [a.name for a in node.names]
            elif isinstance(node, ast.ImportFrom) and node.level == 0:
                names = [node.module or ""]
            for name in names:
                top = name.split(".")[0]
                if top in sys.stdlib_module_names or top == "crecsearch":
                    continue
                if INSTALLED_AS.get(top, top).lower() not in declared:
                    missing.add(f"{path.name}: {top}")
    assert not missing, f"add to the dev extra in crecsearch/pyproject.toml: {sorted(missing)}"


def test_dev_extra_has_what_the_ocr_script_and_progress_bars_load_when_used():
    # scripts/ocr_pdfs.py draws pages with pypdfium2 and the CLI shows tqdm bars; both are
    # imported only when used, and their tests fail (or skip) without them.
    assert {"pypdfium2", "tqdm"} <= _declared()
