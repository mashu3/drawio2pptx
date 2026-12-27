"""
Lists the style settings of draw.io that FEATURES.md does not mention, which is useful for a new version of draw.io:

    python -m tests.visual.settings [version]
"""
import re
import sys
from pathlib import Path
from urllib.request import urlopen

from drawio2pptx.stencil.library import DRAWIO_VERSION

_PROGRAM = "https://raw.githubusercontent.com/jgraph/drawio/{}/src/main/webapp/js/viewer-static.min.js"
_FEATURES = Path(__file__).resolve().parents[2] / "FEATURES.md"
# Settings of single shapes, and names that are no settings. fixedHeader is always on
_LEFT_OUT = {
    "dot", "fillColor3", "fixedHeader", "hyphen", "margin", "rect", "roundRect", "strokeColor2", "strokeColor3",
    "textColor", "textColor2", "textSize",
}


def find_unknown_settings(program: str, features: str) -> list:
    """The settings that the code of draw.io has a constant for, but the text does not name."""
    names = set(re.findall(r'\bSTYLE_\w+:\s*"(\w+)"', program)) - _LEFT_OUT
    known = set(re.findall(r"\w+", features))
    return sorted(name for name in names if name not in known and not name.startswith("indicator"))


if __name__ == "__main__":
    version = sys.argv[1] if len(sys.argv) > 1 else DRAWIO_VERSION
    with urlopen(_PROGRAM.format(version)) as response:
        unknown = find_unknown_settings(response.read().decode("utf-8"), _FEATURES.read_text(encoding="utf-8"))
    print("\n".join(unknown) or f"FEATURES.md names all settings of draw.io {version}")
