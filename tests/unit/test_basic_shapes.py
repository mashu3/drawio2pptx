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


def test_uml_frame_fills_only_the_title():
    tag, frame = draw("umlframe", 200, 300)
    assert corners(tag) == [(0, 0), (60, 0), (60, 15), (50, 30), (0, 30)]
    assert corners(frame) == [(60, 0), (200, 0), (200, 300), (0, 300), (0, 30)]
    assert (tag.fill, frame.fill, frame.stroke) == (SHAPE_FILL, None, SHAPE_STROKE)


def test_uml_frame_with_a_body_color():
    body, tag, _ = draw("umlframe", 200, 300, swimlaneFillColor="#00ff00", width="80", height="40")
    assert (body.fill.upper(), body.stroke) == ("00FF00", None)
    assert (corners(tag)[2:4], tag.fill) == ([(80, 25), (70, 40)], SHAPE_FILL)


@pytest.mark.parametrize("style, end, dashed", [
    ({}, 40, True), ({"size": "50", "rounded": "1"}, 50, True), ({"lifelineDashed": "0"}, 40, False),
])
def test_uml_lifeline_is_a_box_with_a_line(style, end, dashed):
    box, line = draw("umllifeline", 200, 300, **style)
    assert max(y for _, y in corners(box)) == end
    assert corners(line) == [(100, end), (100, 300)]
    assert (box.dashed, line.dashed, line.fill) == (False, dashed, None)


def test_uml_lifeline_without_room_for_the_line():
    assert len(draw("umllifeline", 200, 30)) == 1


def test_unknown_name():
    assert basic_shape("rectangle", {}, 10, 10) is None
