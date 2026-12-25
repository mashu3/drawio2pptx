"""Shapes that draw.io draws in code."""
import pytest

from drawio2pptx.stencil.basic import basic_shape
from drawio2pptx.stencil.drawing import SHAPE_FILL, SHAPE_STROKE, draw_stencil


def draw(name, w, h, **style):
    return draw_stencil(basic_shape(name, style, w, h), style, 0, 0, w, h)


def corners(part):
    return [tuple(round(v, 6) for v in values[-2:]) for op, *values in part.commands if op != "Z"]


def box(part):
    xs, ys = zip(*corners(part))
    return min(xs), min(ys), max(xs), max(ys)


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


@pytest.mark.parametrize("style, left, right, tab_height", [
    ({}, 60, 120, 20),
    ({"tabWidth": "50", "tabHeight": "17", "tabPosition": "left"}, 0, 50, 17),
    ({"tabWidth": "500", "tabHeight": "500"}, 0, 120, 80),
])
def test_folder_is_a_box_with_a_tab(style, left, right, tab_height):
    (part,) = draw("folder", 120, 80, **style)
    points = corners(part)
    assert points[:4] == [(left, tab_height), (left, 0), (right, 0), (right, tab_height)]
    assert points[4:8] == [(0, tab_height), (120, tab_height), (120, 80), (0, 80)]
    assert (part.fill, part.stroke) == (SHAPE_FILL, SHAPE_STROKE)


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


def test_states():
    """The dot is 4 px smaller than the shape on every side; only the end state has a ring."""
    (dot,) = draw("startstate", 30, 50)
    assert box(dot) == (4, 4, 26, 46)
    dot, ring = draw("endstate", 30, 30)
    assert (box(dot), box(ring)) == ((4, 4, 26, 26), (0, 0, 30, 30))
    assert (dot.fill, ring.fill, ring.stroke) == (SHAPE_FILL, None, SHAPE_STROKE)


@pytest.mark.parametrize("name, head", [
    ("umlActor", (10, 0, 30, 10)), ("umlBoundary", (40 / 6, 0, 40, 40)),
    ("umlEntity", (0, 0, 40, 40)), ("umlControl", (0, 5, 40, 40)),
])
def test_lifeline_starts_with_its_participant(name, head):
    """The symbol is 40 px high and the line goes on below it."""
    alone = draw(name.lower(), 40, 40)
    assert [box(p) for p in alone if p.fill] == [pytest.approx(head)]
    lifeline = draw("umllifeline", 40, 300, participant=name)
    assert [p.commands for p in lifeline[:-1]] == [p.commands for p in alone]
    assert corners(lifeline[-1]) == [(20, 40), (20, 300)] and lifeline[-1].dashed


def test_unknown_name():
    assert basic_shape("rectangle", {}, 10, 10) is None


# ---- BPMN ----
def bpmn(**style):
    return draw("mxgraph.bpmn.shape", 100, 100, **style)


def test_bpmn_gateway_is_a_diamond_with_a_sign():
    diamond, sign = bpmn(background="gateway", symbol="parallelGw")
    assert corners(diamond) == [(50, 0), (100, 50), (50, 100), (0, 50)]
    assert box(sign) == (25, 25, 75, 75)
    assert (diamond.fill, sign.fill, sign.stroke) == (SHAPE_FILL, SHAPE_STROKE, None)


@pytest.mark.parametrize("outline, boxes, dashed, width", [
    ("standard", [(0, 0, 100, 100)], False, 2),
    ("eventNonint", [(0, 0, 100, 100)], True, 2),
    ("catching", [(0, 0, 100, 100), (2, 2, 98, 98)], False, 2),
    ("boundNonint", [(0, 0, 100, 100), (2, 2, 98, 98)], True, 2),
    ("throwing", [(0, 0, 100, 100), (4, 4, 96, 96)], False, 2),
    ("end", [(0, 0, 100, 100)], False, 6),
])
def test_bpmn_event_has_rings(outline, boxes, dashed, width):
    rings = bpmn(outline=outline, strokeWidth="2")
    assert [box(ring) for ring in rings] == [pytest.approx(expected) for expected in boxes]
    assert {(ring.dashed, ring.stroke_width) for ring in rings} == {(dashed, width)}


def test_bpmn_symbol_is_solid_if_the_event_throws():
    assert [part.fill for part in bpmn(outline="catching", symbol="signal")][-1] == SHAPE_FILL
    assert [part.fill for part in bpmn(outline="end", symbol="signal")][-1] == SHAPE_STROKE


def test_unknown_bpmn_symbol_is_left_out():
    assert len(bpmn(outline="standard", symbol="unknown")) == 1
