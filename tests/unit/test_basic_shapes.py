"""Shapes that draw.io draws in code."""
import pytest

from drawio2pptx.stencil.basic import basic_shape
from drawio2pptx.stencil.drawing import SHAPE_FILL, SHAPE_STROKE, draw_stencil


def draw(name, w, h, **style):
    return draw_stencil(basic_shape(name, style, w, h), style, 0, 0, w, h)


def corners(part):
    return [tuple(round(v, 6) for v in values[-2:]) for op, *values in part.commands if op != "Z"]


@pytest.mark.parametrize("direction, tip", [("east", (80, 20)), ("south", (40, 40)), ("west", (0, 20)), ("north", (40, 0))])
def test_triangle_points_in_its_direction(direction, tip):
    (part,) = draw("triangle", 80, 40, direction=direction)
    assert corners(part)[1] == tip
    assert (part.fill, part.stroke) == (SHAPE_FILL, SHAPE_STROKE)


@pytest.mark.parametrize("style, size", [({}, 30), ({"size": "10"}, 10), ({"size": "500"}, 60), ({"size": "x"}, 30)])
def test_note_keeps_the_size_of_its_folded_corner(style, size):
    outline, fold = draw("note", 100, 60, **style)
    assert corners(outline)[1:3] == [(100 - size, 0), (100, size)]
    assert corners(fold) == [(100 - size, 0), (100 - size, size), (100, size)]
    assert fold.fill is None


def test_uml_actor_fills_only_the_head():
    head, body = draw("umlactor", 30, 60, strokeWidth="2", dashed="1")
    assert head.fill == SHAPE_FILL and body.fill is None
    assert (body.stroke_width, body.dashed) == (2, True)
    assert {(0, 60), (30, 60), (0, 20), (30, 20)} <= set(corners(body))


def test_unknown_name():
    assert basic_shape("rectangle", {}, 10, 10) is None
