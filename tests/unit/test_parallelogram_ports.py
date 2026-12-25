"""Test for boundary calculation of parallelogram connection points (exitX/exitY, entryX/entryY)"""

from drawio2pptx.data.shapes import PARALLELOGRAM_SKEW
from drawio2pptx.geom.perimeter import Outline, Rect, anchor_point


def _approx(a: float, b: float, tol: float = 1e-6) -> bool:
    return abs(a - b) <= tol


def test_parallelogram_right_edge_midpoint_is_on_edge():
    shape = Rect(100.0, 200.0, 120.0, 50.0)

    x, y = anchor_point(Outline(shape, "parallelogram"), rel_x=1.0, rel_y=0.5)

    offset = float(PARALLELOGRAM_SKEW) * shape.h
    expected_x = shape.x + shape.w - offset / 2.0
    expected_y = shape.y + shape.h / 2.0

    assert _approx(x, expected_x)
    assert _approx(y, expected_y)


def test_parallelogram_left_edge_midpoint_is_on_edge():
    shape = Rect(10.0, 20.0, 200.0, 80.0)

    x, y = anchor_point(Outline(shape, "parallelogram"), rel_x=0.0, rel_y=0.5)

    offset = float(PARALLELOGRAM_SKEW) * shape.h
    expected_x = shape.x + offset / 2.0
    expected_y = shape.y + shape.h / 2.0

    assert _approx(x, expected_x)
    assert _approx(y, expected_y)


def test_parallelogram_corners_match_rel_coordinates():
    """draw.io aims at the center, which can miss the slanted corners by less than 3 px."""
    shape = Rect(0.0, 0.0, 100.0, 40.0)

    offset = float(PARALLELOGRAM_SKEW) * shape.h

    # top-left (rel_y=0 on left edge)
    x, y = anchor_point(Outline(shape, "parallelogram"), rel_x=0.0, rel_y=0.0)
    assert _approx(x, shape.x + offset, tol=3.0)
    assert _approx(y, shape.y, tol=3.0)

    # bottom-left
    x, y = anchor_point(Outline(shape, "parallelogram"), rel_x=0.0, rel_y=1.0)
    assert _approx(x, shape.x, tol=3.0)
    assert _approx(y, shape.y + shape.h, tol=3.0)

    # top-right
    x, y = anchor_point(Outline(shape, "parallelogram"), rel_x=1.0, rel_y=0.0)
    assert _approx(x, shape.x + shape.w, tol=3.0)
    assert _approx(y, shape.y, tol=3.0)

    # bottom-right
    x, y = anchor_point(Outline(shape, "parallelogram"), rel_x=1.0, rel_y=1.0)
    assert _approx(x, shape.x + shape.w - offset, tol=3.0)
    assert _approx(y, shape.y + shape.h, tol=3.0)
