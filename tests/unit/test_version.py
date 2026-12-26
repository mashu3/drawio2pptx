"""The version is written in several files, which a release has to change together."""
import json
import re

import drawio2pptx
from tests.conftest import ROOT_DIR


def test_versions_are_equal():
    project = re.search(r'^version = "(.+)"$', (ROOT_DIR / "pyproject.toml").read_text(), re.M)
    package = json.loads((ROOT_DIR / "js" / "package.json").read_text())
    lock = json.loads((ROOT_DIR / "js" / "package-lock.json").read_text())
    assert {project[1], package["version"], lock["version"], lock["packages"][""]["version"]} == {drawio2pptx.__version__}
