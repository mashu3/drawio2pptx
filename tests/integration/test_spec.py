"""The test cases in spec/, which both versions of the converter have to pass."""
import copy
import json
import re

import jsonschema
import pytest
from lxml import etree as ET

from drawio2pptx.model import pages_from_json, pages_to_json
from tests.spec_tools import (
    CASES, SPEC, find_differences, find_xml_differences, load_model, make_schema, write_slides,
)

SCHEMA = json.loads((SPEC / "model.schema.json").read_text(encoding="utf-8"))


def read_json(name, file, default=None):
    path = SPEC / "cases" / name / file
    return json.loads(path.read_text(encoding="utf-8")) if path.exists() else default


@pytest.mark.parametrize("name", CASES)
def test_from_drawio_to_the_model(name, tmp_path):
    model, warnings = load_model(SPEC / "cases" / name / "input.drawio", tmp_path)
    assert find_differences(read_json(name, "model.json"), model) == []
    assert warnings == read_json(name, "warnings.json", {"model": []})["model"]


@pytest.mark.parametrize("name", CASES)
def test_from_the_model_to_slides(name, tmp_path):
    slides, warnings = write_slides(read_json(name, "model.json"), tmp_path)
    expected = ET.parse(SPEC / "cases" / name / "slides.xml").getroot()
    assert find_xml_differences(expected, slides) == []
    assert warnings == read_json(name, "warnings.json", {"slides": []})["slides"]
    for slide in slides.iter("slide"):
        ids = [node.get("id") for node in slide.iter("{*}cNvPr")]
        assert len(ids) == len(set(ids)), "PowerPoint repairs slides whose shapes share an id"


@pytest.mark.parametrize("name", CASES)
def test_model_follows_the_schema(name):
    model = read_json(name, "model.json")
    jsonschema.validate(model, SCHEMA, jsonschema.Draft202012Validator)
    assert json.loads(pages_to_json(pages_from_json(json.dumps(model)))) == model


def test_schema_describes_the_classes_of_the_model():
    jsonschema.Draft202012Validator.check_schema(SCHEMA)
    assert make_schema() == SCHEMA


def test_comparison_finds_differences():
    """A comparison that accepts everything would make the other tests worthless."""
    model = read_json("connector-arrows", "model.json")
    changed = copy.deepcopy(model)
    changed["pages"][0]["elements"][0]["points"][0][0] += 0.01
    del changed["pages"][0]["elements"][1]["end_arrow"]
    assert len(find_differences(model, changed)) == 2

    slides = ET.parse(SPEC / "cases" / "connector-arrows" / "slides.xml").getroot()
    changed = copy.deepcopy(slides)
    offsets = list(changed.iter("{*}off"))
    offsets[0].set("x", str(int(offsets[0].get("x")) + 1))  # rounding
    offsets[1].set("x", str(int(offsets[1].get("x")) + 2))
    changed.find(".//{*}headEnd").set("type", "none")
    assert len(find_xml_differences(slides, changed)) == 2


# ---- FEATURES.md ----
def read_features():
    """The rows of the tables in FEATURES.md: feature, Python, JavaScript, notes, tests."""
    text = (SPEC.parent / "FEATURES.md").read_text(encoding="utf-8")
    rows = [[cell.strip() for cell in line.strip("|").split("|")] for line in text.splitlines() if line.startswith("|")]
    return [row for row in rows if row[0] != "Feature" and not row[0].startswith("---")]


def test_features_have_a_status_and_a_test():
    rows = read_features()
    assert rows and all(len(row) == 5 for row in rows)
    for feature, python, javascript, notes, tests in rows:
        assert {python, javascript} <= {"✅", "🔶", "❌", "🚫"}, feature
        assert python in ("❌", "🚫") or tests, feature
        assert {python, javascript} == {"✅"} or notes, feature


def test_every_case_belongs_to_a_feature():
    linked = {name for row in read_features() for name in re.findall(r"\(spec/cases/([\w-]+)\)", row[4])}
    assert linked == set(CASES)
