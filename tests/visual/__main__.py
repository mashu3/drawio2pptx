"""
Compares the slides with draw.io, as pictures. This needs a Mac with PowerPoint, Chrome, Node.js and pdftoppm:

    python -m tests.visual                 all cases of spec/
    python -m tests.visual tables shadow   some of them
    python -m tests.visual my.drawio       other files
    python -m tests.visual --accept        remember the results in scores.json

It writes a page with the pictures side by side. Cases that look worse than in scores.json come first.
"""
import argparse
import hashlib
import html
import json
import re
import shutil
import subprocess
import sys
import zipfile
from dataclasses import asdict
from pathlib import Path
from typing import Any, Dict, List

from lxml import etree as ET
from PIL import Image, ImageDraw

from drawio2pptx import convert
from drawio2pptx.config import ConversionConfig
from drawio2pptx.stencil import library
from tests.spec_tools import CASES, SPEC, _offline
from tests.visual.compare import find_offsets, find_spots, place, read_picture

HERE = Path(__file__).resolve().parent
SCORES = HERE / "scores.json"
RESULTS = HERE / "results"
# PowerPoint shows a message about slides as large as the ones of this case, and waits
LEFT_OUT = {"broken-values"}
# Shapes of the tests that would keep draw.io busy for ever, or make it leave the page
_HANGS = re.compile(r"^mxCellRenderer.*test\.(endless|forbidden)'.*$", re.M)
# PowerPoint may only read and write in its own folder without asking
SHARED = Path.home() / "Library/Containers/com.microsoft.Powerpoint/Data/tmp/drawio2pptx-visual"


def _key(*parts: bytes) -> str:
    return hashlib.sha256(b"\0".join(parts)).hexdigest()[:16]


# ---- pictures ----
def _read_test_stencils() -> Dict[str, str]:
    """The stencils of the cases, by the path at which draw.io looks for them."""
    bundle = library.StencilBundle((SPEC / "stencils.min.js").read_text())
    return {
        f"{name.partition('.')[2].replace('.', '/')}.xml": ET.tostring(library.decode_stencils(data), encoding="unicode")
        for name, data in bundle._data.items()
    }


def draw_with_drawio(sources: Dict[str, Path], offline: bool) -> Dict[str, Path]:
    """Draw diagrams with draw.io, unless there are pictures of the same diagram. Returns the start of their paths."""
    stencils = _read_test_stencils() if offline else {}
    scripts = [_HANGS.sub("", path.read_text()) for path in sorted(SPEC.glob("shapes/*.js"))] if offline else []
    shared = json.dumps([library.DRAWIO_VERSION, stencils, scripts]).encode() + (HERE / "drawio.mjs").read_bytes()
    targets = {name: RESULTS / "drawio" / _key(shared, path.read_bytes()) for name, path in sources.items()}
    diagrams = [
        {"source": str(sources[name].resolve()), "target": str(target)}
        for name, target in targets.items() if not Path(f"{target}.json").exists()
    ]
    if diagrams:
        (RESULTS / "drawio").mkdir(parents=True, exist_ok=True)
        task = RESULTS / "drawio.json"
        task.write_text(json.dumps({
            "diagrams": diagrams, "stencils": stencils, "scripts": scripts,
        }))
        subprocess.run(["node", HERE / "drawio.mjs", library.DRAWIO_VERSION, task], check=True)
    return targets


def draw_with_powerpoint(sources: Dict[str, Path], offline: bool) -> Dict[str, Path]:
    """Convert diagrams and draw the slides with PowerPoint, unless there are pictures of the same slides."""
    folder = RESULTS / "powerpoint"
    folder.mkdir(parents=True, exist_ok=True)
    SHARED.mkdir(parents=True, exist_ok=True)
    targets, new = {}, []
    # The cache could hold the real stencils, which the cases do not use
    config = ConversionConfig()
    if offline:
        config.image_cache_enabled, config.image_cache_dir = False, str(SHARED)
    try:
        for name, path in sources.items():
            file = SHARED / "slides.pptx"
            if offline:
                with _offline():
                    convert(path, file, config)
            else:
                convert(path, file, config)
            with zipfile.ZipFile(file) as package:
                parts = [part for part in sorted(package.namelist()) if part != "docProps/core.xml"]
                key = _key(*(value for part in parts for value in (part.encode(), package.read(part))))
            targets[name] = folder / key
            if key not in new and not list(folder.glob(f"{key}-*.png")):
                file.rename(SHARED / f"{key}.pptx")
                new.append(key)
        for key in new:
            if subprocess.run(["osascript", HERE / "powerpoint.applescript", SHARED, key], check=False).returncode:
                raise SystemExit("PowerPoint does not answer. Look if it shows a message.")
            subprocess.run(["pdftoppm", "-r", "192", "-png", SHARED / f"{key}.pdf", folder / key], check=True)
    finally:
        shutil.rmtree(SHARED)
    return targets


# ---- comparison ----
def compare(name: str, reference: Path, slides: Path) -> Dict[str, Any]:
    """Compare the pages of a diagram with its slides, and write pictures that show the differences."""
    pages = json.loads(Path(f"{reference}.json").read_text())
    pictures = sorted(slides.parent.glob(f"{slides.name}-*.png"), key=lambda path: int(path.stem.rpartition("-")[2]))
    result = {"name": name, "pages": [], "slides": len(pictures)}
    for number, (page, path) in enumerate(zip(pages, pictures), 1):
        if not page:
            print(f"draw.io cannot draw page {number} of {name}")
            result["pages"].append({"score": 0, "files": [], "cells": []})
            continue
        first, second = read_picture(f"{reference}-{number}.png"), read_picture(path)
        # Slides start where the page starts, or elsewhere if the diagram does not fit on it
        places = [(-page["x"], -page["y"]), *find_offsets(first, second)]
        attempts = []
        for x, y in places:
            moved = place(second, x, y, first)
            spots = find_spots(first, moved)
            attempts.append((sum(spot.size for spot in spots), abs(page["x"] + x) + abs(page["y"] + y), x, y, moved, spots))
        score, _, x, y, moved, spots = min(attempts, key=lambda attempt: attempt[:2])
        files = []
        for kind, picture in (("drawio", first), ("powerpoint", moved)):
            image = Image.fromarray(picture.astype("uint8"))
            drawing = ImageDraw.Draw(image)
            for spot in spots:
                drawing.rectangle((spot.x, spot.y, spot.x + spot.w, spot.y + spot.h), outline="#ff00ff")
            files.append(f"{Path(name).stem}-{number}-{kind}.png")
            image.save(RESULTS / files[-1])
        result["pages"].append({
            "score": score, "spots": [asdict(spot) for spot in spots], "files": files,
            "offset": [page["x"] + x, page["y"] + y],
            "cells": [_find_cell(page, spot) for spot in spots],
        })
    return result


def _find_cell(page: Dict[str, Any], spot: Any) -> str:
    """The smallest cell of the diagram around the middle of a difference."""
    x, y = page["x"] + spot.x + spot.w / 2, page["y"] + spot.y + spot.h / 2
    around = [
        cell for cell in page["cells"]
        if cell["box"][0] - 5 <= x <= cell["box"][0] + cell["box"][2] + 5
        and cell["box"][1] - 5 <= y <= cell["box"][1] + cell["box"][3] + 5
    ]
    if not around:
        return ""
    cell = min(around, key=lambda cell: cell["box"][2] * cell["box"][3])
    return f"{cell['id']} ({cell['kind']})"


def is_worse(score: int, before: int) -> bool:
    """Small changes come from other versions of PowerPoint, Chrome or fonts."""
    return score > before * 1.05 + 30


def write_report(results: List[Dict[str, Any]], scores: Dict[str, List[int]]) -> Path:
    """Write a page with all pictures."""
    rows = []
    for result in results:
        before = scores.get(result["name"])
        for index, page in enumerate(result["pages"]):
            old = before[index] if before and index < len(before) else None
            note = "new" if old is None else f"was {old}"
            worse = old is not None and is_worse(page["score"], old)
            title = f"{result['name']}, page {index + 1}: {page['score']} ({note})"
            pictures = "".join(f'<img loading="lazy" src="{html.escape(file)}">' for file in page["files"])
            cells = ", ".join(dict.fromkeys(cell for cell in page["cells"][:12] if cell))
            rows.append(
                f'<h2 class="{"worse" if worse else ""}">{html.escape(title)}</h2>'
                f"<p>{html.escape(cells)}</p><div>{pictures}</div>"
            )
    target = RESULTS / "index.html"
    target.write_text(
        '<!DOCTYPE html><meta charset="utf-8"><title>draw.io and PowerPoint</title><style>'
        "body{font:14px sans-serif;margin:20px}div{display:grid;grid-template-columns:1fr 1fr;gap:10px}"
        "img{max-width:100%;border:1px solid #ccc}.worse{color:#c00}</style>"
        "<h1>draw.io (left) and PowerPoint (right)</h1>" + "".join(rows)
    )
    return target


def main() -> int:
    """Compare the diagrams of the command line. Returns 1 if one of them looks worse than before."""
    parser = argparse.ArgumentParser(prog="python -m tests.visual", description=__doc__,
                                     formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("diagrams", nargs="*", help="names of cases or files")
    parser.add_argument("--accept", action="store_true", help="remember the results")
    options = parser.parse_args()

    scores = json.loads(SCORES.read_text()) if SCORES.exists() else {}
    names = options.diagrams or [name for name in CASES if name not in LEFT_OUT]
    cases = {name: SPEC / "cases" / name / "input.drawio" for name in names if name in CASES}
    others = {name: Path(name) for name in names if name not in CASES}
    results = []
    for sources, offline in ((cases, True), (others, False)):
        if sources:
            references = draw_with_drawio(sources, offline)
            slides = draw_with_powerpoint(sources, offline)
            results += [compare(name, references[name], slides[name]) for name in sources]

    def change(result: Dict[str, Any]) -> tuple:
        now = [page["score"] for page in result["pages"]]
        before = scores.get(result["name"])
        return (bool(before) and any(is_worse(*pair) for pair in zip(now, before)), sum(now))

    results.sort(key=change, reverse=True)
    worse = [result["name"] for result in results if change(result)[0]]
    for result in results:
        now = [page["score"] for page in result["pages"]]
        print(f"{'WORSE ' if result['name'] in worse else ''}{result['name']}: {sum(now)}"
              + (f" (was {sum(scores[result['name']])})" if result["name"] in scores else ""))
    print(write_report(results, scores))
    if options.accept:
        scores.update({
            result["name"]: [page["score"] for page in result["pages"]]
            for result in results if result["name"] in CASES
        })
        SCORES.write_text(json.dumps(dict(sorted(scores.items())), indent=1) + "\n")
        return 0
    return 1 if worse else 0


if __name__ == "__main__":
    sys.exit(main())
