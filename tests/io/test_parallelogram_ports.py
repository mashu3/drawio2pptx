"""Test for boundary calculation of parallelogram connection points (exitX/exitY, entryX/entryY)"""

from drawio2pptx.geom.perimeter import anchor_point
from drawio2pptx.model.intermediate import ShapeElement
from drawio2pptx.config import PARALLELOGRAM_SKEW


def _approx(a: float, b: float, tol: float = 1e-6) -> bool:
    return abs(a - b) <= tol


def test_parallelogram_right_edge_midpoint_is_on_edge():
    shape = ShapeElement(id="s1", x=100.0, y=200.0, w=120.0, h=50.0, shape_type="parallelogram")

    x, y = anchor_point(shape, rel_x=1.0, rel_y=0.5)

    offset = float(PARALLELOGRAM_SKEW) * shape.h
    expected_x = shape.x + shape.w - offset / 2.0
    expected_y = shape.y + shape.h / 2.0

    assert _approx(x, expected_x)
    assert _approx(y, expected_y)


def test_parallelogram_left_edge_midpoint_is_on_edge():
    shape = ShapeElement(id="s1", x=10.0, y=20.0, w=200.0, h=80.0, shape_type="parallelogram")

    x, y = anchor_point(shape, rel_x=0.0, rel_y=0.5)

    offset = float(PARALLELOGRAM_SKEW) * shape.h
    expected_x = shape.x + offset / 2.0
    expected_y = shape.y + shape.h / 2.0

    assert _approx(x, expected_x)
    assert _approx(y, expected_y)


def test_parallelogram_corners_match_rel_coordinates():
    """draw.io aims at the center, which can miss the slanted corners by less than 3 px."""
    shape = ShapeElement(id="s1", x=0.0, y=0.0, w=100.0, h=40.0, shape_type="parallelogram")

    offset = float(PARALLELOGRAM_SKEW) * shape.h

    # top-left (rel_y=0 on left edge)
    x, y = anchor_point(shape, rel_x=0.0, rel_y=0.0)
    assert _approx(x, shape.x + offset, tol=3.0)
    assert _approx(y, shape.y, tol=3.0)

    # bottom-left
    x, y = anchor_point(shape, rel_x=0.0, rel_y=1.0)
    assert _approx(x, shape.x, tol=3.0)
    assert _approx(y, shape.y + shape.h, tol=3.0)

    # top-right
    x, y = anchor_point(shape, rel_x=1.0, rel_y=0.0)
    assert _approx(x, shape.x + shape.w, tol=3.0)
    assert _approx(y, shape.y, tol=3.0)

    # bottom-right
    x, y = anchor_point(shape, rel_x=1.0, rel_y=1.0)
    assert _approx(x, shape.x + shape.w - offset, tol=3.0)
    assert _approx(y, shape.y + shape.h, tol=3.0)
