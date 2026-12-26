"""
Tools for the test cases in spec/, which both versions of the converter have to pass.

After a change of the output, look at the differences that this command makes, and commit them:

    python -m tests.spec_tools
"""
import io
import json
import math
import re
from contextlib import contextmanager
from dataclasses import MISSING, fields, is_dataclass
from pathlib import Path
from typing import Any, Dict, List, Literal, Tuple, Union, get_args, get_origin, get_type_hints
from unittest.mock import patch

from lxml import etree as ET

from drawio2pptx.config import ConversionConfig
from drawio2pptx.loader import DrawIOLoader
from drawio2pptx.logger import ConversionLogger
from drawio2pptx.model import Element, Page, pages_from_json, pages_to_json
from drawio2pptx.model.intermediate import ConnectorElement, GroupElement, ShapeElement, TableElement, TextElement
from drawio2pptx.stencil import library
from drawio2pptx.writer import PPTXWriter

SPEC = Path(__file__).resolve().parent.parent / "spec"
CASES = sorted(path.parent.name for path in SPEC.glob("cases/*/input.drawio"))

_NS_P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
_NS_R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
_NUMBER = re.compile(r"-?\d+(\.\d+)?")


# ---- the two steps of a conversion ----
@contextmanager
def _offline():
    """Take stencils from spec/stencils.min.js, scripts from spec/shapes, and nothing from the network."""
    def refuse(*args, **options):
        raise OSError("no network in tests")

    def read(url: str) -> bytes:
        folder, _, name = url.partition("/webapp/")[2].partition("/")
        return (SPEC / name if folder == "js" else SPEC / folder / name).read_bytes()

    with patch.object(library, "_bundles", {}), patch.object(library, "_scripts", {}), \
            patch.object(library, "_download", read), \
            patch("urllib.request.urlopen", refuse):
        yield


def _config(folder: Path) -> ConversionConfig:
    return ConversionConfig(image_cache_enabled=False, image_cache_dir=str(folder))


def load_model(source: Path, folder: Path) -> Tuple[Any, List[str]]:
    """Convert a draw.io file to the JSON data of the model. Returns it and the warnings."""
    config = _config(folder)
    logger = ConversionLogger(config=config)
    with _offline():
        pages = DrawIOLoader(logger=logger, config=config).load(source)
    data = json.loads(pages_to_json(pages), parse_float=lambda text: round(float(text), 6))
    return data, [warning.message for warning in logger.get_warnings()]


def write_slides(model: Any, folder: Path) -> Tuple[ET._Element, List[str]]:
    """Convert the JSON data of a model to slides. Returns their shapes as XML and the warnings."""
    config = _config(folder)
    logger = ConversionLogger(config=config)
    with _offline():
        presentation = PPTXWriter(logger=logger, config=config).write(pages_from_json(json.dumps(model)))
    presentation.save(io.BytesIO())

    result = ET.Element("slides", width=str(presentation.slide_width), height=str(presentation.slide_height))
    for slide in presentation.slides:
        parent = ET.SubElement(result, "slide")
        data = ET.fromstring(slide.part.blob).find(f"{_NS_P}cSld")
        if data.get("name"):
            parent.set("name", data.get("name"))
        parent.extend(data.findall(f"{_NS_P}bg"))
        tree = data.find(f"{_NS_P}spTree")
        parent.extend(child for child in list(tree) if child.tag not in (f"{_NS_P}nvGrpSpPr", f"{_NS_P}grpSpPr"))
        for element in parent.iter():
            for name in (f"{_NS_R}id", f"{_NS_R}embed"):
                if element.get(name):
                    # The number of a relation says nothing, unlike its target
                    relation = slide.part.rels[element.get(name)]
                    target = "slide" if relation.reltype.endswith("/slide") else "image"
                    element.set(name, relation.target_ref if relation.is_external else target)
    ET.cleanup_namespaces(result, top_nsmap={
        "a": "http://schemas.openxmlformats.org/drawingml/2006/main", "p": _NS_P[1:-1], "r": _NS_R[1:-1],
    })
    return result, [warning.message for warning in logger.get_warnings()]


# ---- comparison ----
def find_differences(expected: Any, actual: Any, path: str = "") -> List[str]:
    """Compare JSON data. Numbers may differ by a rounding error."""
    if isinstance(expected, (int, float)) and isinstance(actual, (int, float)) and not isinstance(expected, bool):
        same = math.isclose(expected, actual, rel_tol=1e-6, abs_tol=1e-4)
        return [] if same else [f"{path}: {actual} instead of {expected}"]
    if isinstance(expected, dict) and isinstance(actual, dict):
        keys = [*expected, *(key for key in actual if key not in expected)]
        pairs = [(f"{path}/{key}", expected.get(key), actual.get(key)) for key in keys]
    elif isinstance(expected, list) and isinstance(actual, list) and len(expected) == len(actual):
        pairs = [(f"{path}/{index}", *pair) for index, pair in enumerate(zip(expected, actual))]
    else:
        return [] if expected == actual else [f"{path}: {actual!r} instead of {expected!r}"]
    return [difference for name, a, b in pairs for difference in find_differences(a, b, name)]


def xml_to_data(element: ET._Element) -> Any:
    """Turn XML into data for find_differences. The order of attributes and the space between tags do not matter."""
    attributes = {
        ET.QName(name).localname: float(value) if _NUMBER.fullmatch(value) else value
        for name, value in element.attrib.items()
    }
    text = element.text or ""
    return [element.tag, attributes, text if not len(element) else "", [xml_to_data(child) for child in element]]


def find_xml_differences(expected: ET._Element, actual: ET._Element) -> List[str]:
    """Compare slides. Lengths may differ by one EMU, because they are cut to whole numbers."""
    differences = find_differences(xml_to_data(expected), xml_to_data(actual))
    pattern = re.compile(r": (-?[\d.]+) instead of (-?[\d.]+)$")
    return [
        text for text in differences
        if not (match := pattern.search(text)) or abs(float(match[1]) - float(match[2])) > 1
    ]


# ---- JSON schema ----
def make_schema() -> Dict[str, Any]:
    """Describe the JSON form of the model, from its classes."""
    names = {
        ShapeElement: "shape", ConnectorElement: "connector", TextElement: "text", GroupElement: "group",
        TableElement: "table",
    }
    definitions: Dict[str, Any] = {}

    def describe(hint: Any) -> Dict[str, Any]:
        origin, arguments = get_origin(hint), get_args(hint)
        if hint == Element:
            return {"oneOf": [describe(argument) for argument in arguments]}
        if origin is Union:  # Optional
            return describe(arguments[0])
        if origin is Literal:
            return {"enum": list(arguments)}
        if origin is list:
            return {"type": "array", "items": describe(arguments[0])}
        if origin is tuple:
            size = len(arguments)
            return {"type": "array", "items": describe(arguments[0]), "minItems": size, "maxItems": size}
        if hint is tuple:  # a command of a VectorPart
            return {
                "type": "array",
                "prefixItems": [{"enum": ["M", "L", "C", "Z"]}],
                "items": {"type": "number"},
            }
        if is_dataclass(hint):
            if hint.__name__ not in definitions:
                definitions[hint.__name__] = {}
                definitions[hint.__name__] = describe_class(hint)
            return {"$ref": f"#/$defs/{hint.__name__}"}
        return {str: {"type": "string"}, bool: {"type": "boolean"}, int: {"type": "integer"}, float: {"type": "number"}}[hint]

    def describe_class(cls: type) -> Dict[str, Any]:
        hints, properties, required = get_type_hints(cls), {}, []
        if cls in names:
            properties["type"] = {"const": names[cls]}
            required.append("type")
        for item in fields(cls):
            properties[item.name] = describe(hints[item.name])
            if item.default is MISSING and item.default_factory is MISSING:
                required.append(item.name)
            elif item.default is not MISSING and item.default is not None:
                default = item.default
                properties[item.name]["default"] = list(default) if isinstance(default, tuple) else default
        result = {"type": "object", "description": " ".join(cls.__doc__.split()), "properties": properties}
        return {**result, **({"required": required} if required else {}), "additionalProperties": False}

    pages = {"type": "array", "items": describe(Page)}
    return {
        "$schema": "https://json-schema.org/draft/2020-12/schema",
        "title": "Intermediate model of drawio2pptx",
        "description": "What to draw on each slide. Lengths are in px and colors are RRGGBB. "
                       "Properties that are missing have their default, or no value if there is no default.",
        "type": "object",
        "properties": {"pages": pages},
        "required": ["pages"],
        "additionalProperties": False,
        "$defs": dict(sorted(definitions.items())),
    }


# ---- update ----
def format_json(data: Any) -> str:
    """JSON with short lists of numbers and small objects on one line."""
    text = json.dumps(data, ensure_ascii=False)
    if len(text) <= 100:
        return text
    if isinstance(data, dict):
        rows, ends = [f"{json.dumps(key)}: {format_json(value)}" for key, value in data.items()], "{}"
    elif isinstance(data, list):
        rows, ends = [format_json(value) for value in data], "[]"
    else:
        return text
    body = ",\n".join(rows).replace("\n", "\n  ")
    return f"{ends[0]}\n  {body}\n{ends[1]}"


def _write(path: Path, content: str) -> None:
    path.write_bytes(content.encode())  # the same line ends on every system


def update() -> None:
    """Write the schema and the expected results of all cases."""
    import tempfile

    _write(SPEC / "model.schema.json", format_json(make_schema()) + "\n")
    with tempfile.TemporaryDirectory() as folder:
        for name in CASES:
            case = SPEC / "cases" / name
            model, warnings = load_model(case / "input.drawio", Path(folder))
            slides, more = write_slides(model, Path(folder))
            _write(case / "model.json", format_json(model) + "\n")
            _write(case / "slides.xml", ET.tostring(slides, pretty_print=True, encoding="unicode"))
            if warnings or more:
                _write(case / "warnings.json", format_json({"model": warnings, "slides": more}) + "\n")
            else:
                (case / "warnings.json").unlink(missing_ok=True)


if __name__ == "__main__":
    update()
