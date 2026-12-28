"""
Converts the diagrams of spec/ with values that are replaced at random, which must neither fail nor lead to files
that PowerPoint cannot open. The JavaScript version has the same test.
"""
import faulthandler
import html
import json
import random
import re

import pytest
from lxml import etree as ET

from tests.spec_tools import CASES, SPEC, load_model, write_slides

LIMITS = json.loads((SPEC / "limits.json").read_text(encoding="utf-8"))
DIAGRAMS_PER_SEED = 25
SECONDS_PER_DIAGRAM = 60

_ATTRIBUTE = re.compile(r'(?<= )([\w-]+)="([^"]*)"')
_STYLE_VALUE = re.compile("(?<==)[^;]*")
_NUMBER = re.compile(r"(?<![#\w.])\d+(?:\.\d+)?")  # Not those of characters such as &#10;
_TEXTS = {"name", "descr", "title", "tooltip", "typeface", "char"}


def _replace_one(text: str, pattern: "re.Pattern[str]", value: str, chance: random.Random) -> str:
    """Replace one of the places where a pattern is found."""
    matches = list(pattern.finditer(text))
    if not matches:
        return text
    match = chance.choice(matches)
    return text[:match.start()] + value + text[match.end():]


def break_values(diagram: str, chance: random.Random) -> str:
    """Replace some attributes, entries of styles and numbers in labels."""
    for _ in range(chance.randint(1, 40)):
        # First a name, so that those that are only there once, such as pageWidth, are as likely as others
        matches = list(_ATTRIBUTE.finditer(diagram))
        name = chance.choice(sorted({match[1] for match in matches}))
        match = chance.choice([match for match in matches if match[1] == name])
        content = match[2]
        value = html.escape(chance.choice(LIMITS["values"])).replace("\t", "&#9;")
        if name == "style":
            value = _replace_one(content, _STYLE_VALUE, value, chance)
        elif name in ("value", "label"):
            value = _replace_one(content, _NUMBER, value, chance)
        diagram = diagram[:match.start(2)] + value + diagram[match.end(2):]
    return diagram


def find_wrong_numbers(slides: ET._Element) -> list:
    """The attributes with numbers that PowerPoint does not accept."""
    wrong = []
    for element in slides.iter(ET.Element):
        tag = ET.QName(element).localname
        for name, value in element.attrib.items():
            limits = LIMITS["ranges"].get(f"{tag} {name}")
            if limits and not (re.fullmatch(r"-?\d+", value) and limits[0] <= int(value) <= limits[1]):
                wrong.append(f'{tag} {name}="{value}"')
            elif name not in _TEXTS and re.search(r"\b(nan|inf|NaN|Infinity)\b", value):
                wrong.append(f'{tag} {name}="{value}"')
    return wrong


@pytest.mark.parametrize("seed", range(8))
def test_diagrams_with_random_values(seed, tmp_path):
    chance = random.Random(seed)
    for number in range(DIAGRAMS_PER_SEED):
        case = chance.choice(CASES)
        diagram = break_values((SPEC / "cases" / case / "input.drawio").read_text(encoding="utf-8"), chance)
        path = tmp_path / f"{case}-{number}.drawio"
        path.write_text(diagram, encoding="utf-8")
        faulthandler.dump_traceback_later(SECONDS_PER_DIAGRAM, exit=True)  # Works on Windows too
        try:
            slides, _ = write_slides(load_model(path, tmp_path)[0], tmp_path)
        except Exception as error:
            raise AssertionError(f"{path} cannot be converted") from error
        finally:
            faulthandler.cancel_dump_traceback_later()
        assert find_wrong_numbers(slides) == [], path
