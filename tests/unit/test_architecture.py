"""Rules for the structure of the package."""
import ast
from graphlib import TopologicalSorter
from pathlib import Path

import drawio2pptx

ROOT = Path(drawio2pptx.__file__).parent


def _imported_modules(path: Path, modules: set) -> set:
    package = ["drawio2pptx", *path.relative_to(ROOT).parts[:-1]]
    imported = set()
    for node in ast.walk(ast.parse(path.read_text(encoding="utf-8"))):
        if not isinstance(node, ast.ImportFrom):
            continue
        base = package[:len(package) - node.level + 1] if node.level else []
        name = ".".join([*base, *filter(None, [node.module])])
        imported |= {name, *(f"{name}.{alias.name}" for alias in node.names)} & modules
    return imported


def test_modules_do_not_import_each_other_in_a_circle():
    files = {
        ".".join(["drawio2pptx", *path.relative_to(ROOT).with_suffix("").parts]): path
        for path in ROOT.rglob("*.py") if path.name != "__init__.py"
    }
    graph = {name: _imported_modules(path, set(files)) for name, path in files.items()}
    assert graph["drawio2pptx.main"]  # imports are found
    TopologicalSorter(graph).prepare()  # raises CycleError
