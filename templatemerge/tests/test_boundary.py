"""This folder stands alone: its code and tests import nothing from the repository's other
folders (templatemerge's siblings), so it installs, runs and tests by itself."""
import ast
from pathlib import Path

HERE = Path(__file__).resolve().parents[1]
OTHERS = {"crecsearch", "webapp", "tests"}


def _imports(path: Path) -> set[str]:
    names = set()
    for node in ast.walk(ast.parse(path.read_text(encoding="utf-8"))):
        if isinstance(node, ast.Import):
            names |= {a.name.split(".")[0] for a in node.names}
        elif isinstance(node, ast.ImportFrom) and node.level == 0 and node.module:
            names.add(node.module.split(".")[0])
    return names


def test_imports_nothing_from_the_other_folders():
    files = [p for d in ("src", "tests", "scripts") for p in (HERE / d).rglob("*.py")]
    assert files
    found = {p.relative_to(HERE).as_posix(): sorted(_imports(p) & OTHERS) for p in files}
    assert not {k: v for k, v in found.items() if v}


def test_only_outlook_py_touches_outlook():
    # Carter's rule: everything else is plain Python, tested against templatemerge.testing.fakes
    outlook = {"win32com", "pythoncom", "pywintypes", "win32api"}
    users = [p.name for p in (HERE / "src").rglob("*.py") if _imports(p) & outlook]
    assert users == ["outlook.py"]
