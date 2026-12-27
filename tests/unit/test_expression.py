"""Tests for the expressions and drawings of shapes.json."""
import json
from pathlib import Path

import pytest

import drawio2pptx.stencil.basic as basic
from drawio2pptx.stencil.drawing import draw_stencil
from drawio2pptx.stencil.expression import calculate


@pytest.mark.parametrize("text, expected", [
    ("w/2-1.5*h", 2.0), ("-(w+h)*.5", -6.0), ("min(w, h, 3)", 2.0), ("clamp(50, w)", 10.0), ("clamp(-5, w)", 0.0),
    ("if(w>h, 1, 2)", 1.0), ("if((w==10)*(h>=3), 1, 2)", 2.0), ("w/0", 0.0), ("round(2.5)", 3.0), ("w--1", 11.0),
])
def test_calculate(text, expected) -> None:
    assert calculate(text, {"w": 10.0, "h": 2.0}) == pytest.approx(expected)


SHAPES = json.loads((Path(basic.__file__).parent / "shapes.json").read_text(encoding="utf-8"))


@pytest.mark.parametrize("name", SHAPES)
@pytest.mark.parametrize("w, h", [(120, 80), (3, 200), (200, 1)])
def test_every_shape_can_be_drawn_in_any_size(name, w, h) -> None:
    for style in ({}, {"rounded": "1", "boundedLbl": "1", "direction": "south"}):
        draw_stencil(basic.basic_shape(name, style, w, h), style, 0, 0, w, h)
        assert min(basic.label_insets(name, style, w, h)) >= 0


@pytest.mark.parametrize("direction, expected", [
    ("east", (1, 0, 0, 0)), ("south", (0, 0, 0, 1)), ("west", (0, 0, 1, 0)), ("north", (0, 1, 0, 0)),
])
def test_the_insets_of_labels_turn_with_the_shape(direction, expected) -> None:
    # The space for the lid of a cylinder. shapes.json has it at the top
    insets = basic.label_insets("cylinder", {"direction": direction, "boundedLbl": "1"}, 50, 50)
    assert tuple(int(inset > 0) for inset in insets) == expected
