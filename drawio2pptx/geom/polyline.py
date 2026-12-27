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


def label_point(points: Sequence[Point], position: float, distance: float) -> Point:
    """
    Where the label of a connector is, as draw.io calculates it.

    Args:
        position: Along the path: -1 is its start, 0 the middle and 1 its end
        distance: From the path. It is above lines that run to the right
    """
    segments = [(start, end, math.dist(start, end)) for start, end in zip(points, points[1:])]
    along = math.floor((position / 2 + 0.5) * sum(length for *_, length in segments) + 0.5)
    before = 0.0
    for index, (start, end, length) in enumerate(segments):
        if along < math.floor(before + length + 0.5) or index == len(segments) - 1:
            break
        before += length
    if not length:
        return start
    dx, dy = (end[0] - start[0]) / length, (end[1] - start[1]) / length
    return start[0] + dx * (along - before) + dy * distance, start[1] + dy * (along - before) - dx * distance


def middle_of(points: Sequence[Point]) -> Point:
    """The point halfway along a path. draw.io rounds its distance from the start to whole pixels."""
    length = sum(math.dist(start, end) for start, end in zip(points, points[1:]))
    return point_along(points, math.floor(length / 2 + 0.5) / length)[0] if length else points[0]


# Steps that a curve is divided into where only straight lines can be used
_CURVE_STEPS = 16


def path_segments(points: Sequence[Point], curved: bool, bezier: bool, corner_radius: float) -> List[Tuple[Point, ...]]:
    """
    The lines, quadratic and cubic curves that follow each other from the first point on.

    Each one has its control points and its end. A curve passes the middle of each segment, as in draw.io.
    """
    if bezier and len(points) > 2 and len(points) % 3 == 1:
        return [tuple(points[index:index + 3]) for index in range(1, len(points), 3)]
    result: List[Tuple[Point, ...]] = []
    if curved or bezier:
        for control, end in zip(points[1:-2], points[2:-1]):
            result.append((control, ((control[0] + end[0]) / 2, (control[1] + end[1]) / 2)))
        return result + [tuple(points[-2:]) if len(points) > 2 else (points[-1],)]
    previous = points[0]
    for corner, following in zip(points[1:-1], points[2:]):
        before, after = math.dist(previous, corner), math.dist(corner, following)
        if corner_radius <= 0 or not before or not after:
            result.append((corner,))
            previous = corner
            continue
        start, end = (
            (corner[0] + (x - corner[0]) * part, corner[1] + (y - corner[1]) * part)
            for (x, y), part in (
                (previous, min(corner_radius / before, 0.5)), (following, min(corner_radius / after, 0.5)),
            )
        )
        result += [(start,), (corner, end)]
        previous = end
    return result + [(points[-1],)]


def flatten_path(points: Sequence[Point], curved: bool, bezier: bool, corner_radius: float) -> List[Point]:
    """The path of a connector as straight lines."""
    result = [points[0]]
    for segment in path_segments(points, curved, bezier, corner_radius):
        if len(segment) == 1:
            result.append(segment[0])
            continue
        hull = (result[-1], *segment)
        for step in range(1, _CURVE_STEPS + 1):
            t, level = step / _CURVE_STEPS, hull
            while len(level) > 1:
                level = tuple((a[0] + (b[0] - a[0]) * t, a[1] + (b[1] - a[1]) * t) for a, b in zip(level, level[1:]))
            result.append(level[0])
    return result


def slope_at(points: Sequence[Point], position: Point) -> float:
    """The direction of a path where it is closest to a position, in degrees, so that text along it stands upright."""
    start, end = min(zip(points, points[1:]), key=lambda segment: distance_to_segment(position, *segment))
    angle = math.degrees(math.atan2(end[1] - start[1], end[0] - start[0])) % 360
    return angle - 180 if 90 < angle < 270 else angle


def distance_to_segment(point: Point, start: Point, end: Point, clamp: bool = True) -> float:
    """The distance of a point from a segment or, if it is not clamped, from the whole line."""
    dx, dy = end[0] - start[0], end[1] - start[1]
    length_squared = dx * dx + dy * dy
    if length_squared <= 1e-9:
        return math.dist(point, start) if clamp else 0.0
    t = ((point[0] - start[0]) * dx + (point[1] - start[1]) * dy) / length_squared
    if clamp:
        t = min(max(t, 0.0), 1.0)
    return math.dist(point, (start[0] + t * dx, start[1] + t * dy))


def cut_start(points: Sequence[Point], distance: float) -> List[Point]:
    """Shorten a path at its start. Something of its last segment always remains."""
    points = list(points)
    while distance > 1e-6:
        length = math.dist(points[0], points[1])
        if len(points) > 2 and length <= distance:
            distance -= length
            points.pop(0)
            continue
        if length > 1e-6:
            t = min(distance / length, 0.9)
            (x1, y1), (x2, y2) = points[:2]
            points[0] = (x1 + (x2 - x1) * t, y1 + (y2 - y1) * t)
        break
    return points
