"""
Positions along the path of a connector.
"""
import math
from typing import List, Sequence, Tuple

Point = Tuple[float, float]


def point_along(points: Sequence[Point], fraction: float) -> Tuple[Point, Point]:
    """Return the point at a fraction (0 to 1) of the length of a path, and the vector of the segment it is on."""
    segments = list(zip(points, points[1:]))
    lengths = [math.dist(start, end) for start, end in segments]
    remaining = sum(lengths) * min(max(fraction, 0.0), 1.0)
    for (start, end), length in zip(segments, lengths):
        if length >= remaining:
            t = remaining / max(length, 1e-6)
            vector = (end[0] - start[0], end[1] - start[1])
            return (start[0] + vector[0] * t, start[1] + vector[1] * t), vector
        remaining -= length
    start, end = segments[-1]
    return end, (end[0] - start[0], end[1] - start[1])


def label_normal(vector: Point, orthogonal: bool) -> Point:
    """The direction in which draw.io moves a label away from a segment."""
    dx, dy = vector
    length = math.hypot(dx, dy)
    if length <= 1e-6:
        return (0.0, 1.0)
    if not orthogonal:
        return (-dy / length, dx / length)
    if abs(dx) >= abs(dy):
        return (0.0, -1.0) if dx >= 0 else (0.0, 1.0)
    return (1.0, 0.0) if dy >= 0 else (-1.0, 0.0)


def middle_of(points: Sequence[Point]) -> Point:
    """The point halfway along a path. draw.io rounds its distance from the start to whole pixels."""
    length = sum(math.dist(start, end) for start, end in zip(points, points[1:]))
    return point_along(points, math.floor(length / 2 + 0.5) / length)[0] if length else points[0]
