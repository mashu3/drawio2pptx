"""
Fill rule conversion.

draw.io fills every area an outline winds around ("nonzero"), PowerPoint leaves areas empty
that are covered twice ("even-odd"). Paths where this matters are split into several paths,
which together cover the same area in PowerPoint.
"""
from typing import Dict, List, Optional, Tuple

Point = Tuple[float, float]
_CURVE_STEPS = 8
_SCAN_LINES = 64


def flatten(commands: List[tuple], steps: int = _CURVE_STEPS, shortest: int = 3) -> List[List[Point]]:
    """Convert path commands to polygons, one for each outline with at least the given number of points."""
    outlines: List[List[Point]] = []
    for op, *values in commands:
        points = list(zip(values[::2], values[1::2]))
        if op == "M":
            outlines.append(points)
        elif op == "L" and outlines:
            outlines[-1].extend(points)
        elif op == "C" and outlines:
            p0 = outlines[-1][-1]
            for step in range(1, steps + 1):
                t = step / steps
                weights = ((1 - t) ** 3, 3 * t * (1 - t) ** 2, 3 * t * t * (1 - t), t ** 3)
                outlines[-1].append(tuple(
                    sum(weight * p[axis] for weight, p in zip(weights, (p0, *points))) for axis in (0, 1)
                ))
    return [outline for outline in outlines if len(outline) >= shortest]


def _edges(outline: List[Point]):
    return zip(outline, outline[1:] + outline[:1])


def _is_wound_twice(outlines: List[List[Point]]) -> bool:
    """Return True if a visible area has an even, nonzero winding number."""
    xs = [x for outline in outlines for x, _ in outline]
    ys = [y for outline in outlines for _, y in outline]
    top, height = min(ys), max(ys) - min(ys)
    if not height:
        return False
    tolerance = max(max(xs) - min(xs), height) / 100
    crossings: List[List[Tuple[float, int]]] = [[] for _ in range(_SCAN_LINES)]
    for outline in outlines:
        for (x1, y1), (x2, y2) in _edges(outline):
            if y1 == y2:
                continue
            sign = 1 if y2 > y1 else -1
            low, high = sorted(((y1 - top) / height * _SCAN_LINES - 0.5, (y2 - top) / height * _SCAN_LINES - 0.5))
            for row in range(max(0, int(low)), min(_SCAN_LINES - 1, int(high) + 1) + 1):
                if low <= row < high:
                    y = top + (row + 0.5) * height / _SCAN_LINES
                    crossings[row].append((x1 + (y - y1) * (x2 - x1) / (y2 - y1), sign))
    for row in crossings:
        row.sort()
        winding = 0
        for (x, sign), (next_x, _) in zip(row, row[1:]):
            winding += sign
            if winding and winding % 2 == 0 and next_x - x > tolerance:
                return True
    return False


def _intersection(a: Point, b: Point, c: Point, d: Point) -> Optional[Tuple[float, float]]:
    """Return the positions on a-b and c-d where the two segments cross."""
    rx, ry, sx, sy = b[0] - a[0], b[1] - a[1], d[0] - c[0], d[1] - c[1]
    denominator = rx * sy - ry * sx
    if not denominator:
        return None
    t = ((c[0] - a[0]) * sy - (c[1] - a[1]) * sx) / denominator
    u = ((c[0] - a[0]) * ry - (c[1] - a[1]) * rx) / denominator
    return (t, u) if 0 <= t <= 1 and 0 <= u <= 1 else None


def _simple_loops(outline: List[Point]) -> List[List[Point]]:
    """Cut a polygon at the points where it crosses itself."""
    edges = list(_edges(outline))
    cuts: Dict[int, List[Tuple[float, Point]]] = {}
    for i, (a, b) in enumerate(edges):
        left, right = min(a[0], b[0]), max(a[0], b[0])
        for j in range(i + 2, len(edges)):
            c, d = edges[j]
            if max(c[0], d[0]) < left or min(c[0], d[0]) > right or (i == 0 and j == len(edges) - 1):
                continue
            hit = _intersection(a, b, c, d)
            if hit:
                point = (a[0] + hit[0] * (b[0] - a[0]), a[1] + hit[0] * (b[1] - a[1]))
                cuts.setdefault(i, []).append((hit[0], point))
                cuts.setdefault(j, []).append((hit[1], point))
    loops, trail, seen = [], [], {}
    for i, (a, _) in enumerate(edges):
        for point in [a] + [p for _, p in sorted(cuts.get(i, []))]:
            key = (round(point[0], 6), round(point[1], 6))
            if key in seen:
                start = seen[key]
                loops.append(trail[start:])
                for x, y in trail[start + 1:]:
                    seen.pop((round(x, 6), round(y, 6)), None)
                del trail[start + 1:]
            else:
                seen[key] = len(trail)
                trail.append(point)
    loops.append(trail)
    return [loop for loop in loops if len(loop) > 2 and _area(loop)]


def _area(loop: List[Point]) -> float:
    return sum(x1 * y2 - x2 * y1 for (x1, y1), (x2, y2) in _edges(loop)) / 2


def _contains(loop: List[Point], point: Point) -> bool:
    x, y = point
    inside = False
    for (x1, y1), (x2, y2) in _edges(loop):
        if (y1 > y) != (y2 > y) and x < x1 + (y - y1) * (x2 - x1) / (y2 - y1):
            inside = not inside
    return inside


def _inner_point(loop: List[Point]) -> Point:
    """Return a point inside the loop, in the middle of its widest part at half height."""
    ys = sorted({y for _, y in loop})
    y = max(((b - a, (a + b) / 2) for a, b in zip(ys, ys[1:])))[1]
    xs = sorted(x1 + (y - y1) * (x2 - x1) / (y2 - y1) for (x1, y1), (x2, y2) in _edges(loop) if (y1 > y) != (y2 > y))
    _, x = max((b - a, (a + b) / 2) for a, b in zip(xs[::2], xs[1::2]))
    return x, y


def split_for_even_odd(commands: List[tuple]) -> List[List[tuple]]:
    """Return paths that, filled with the even-odd rule, cover the nonzero area of ``commands``."""
    outlines = flatten(commands)
    if not outlines or not _is_wound_twice(outlines):
        return [commands]
    loops = [loop for outline in outlines for loop in _simple_loops(outline)]
    loops.sort(key=lambda loop: round(abs(_area(loop)), 6), reverse=True)  # Loops of the same size keep their order
    # A loop in the opposite direction cuts a hole into the loop that surrounds it best.
    groups: List[List[List[Point]]] = []
    for loop in loops:
        point = _inner_point(loop)
        candidates = [
            group for group in reversed(groups)
            if _area(group[0]) * _area(loop) < 0 and sum(_contains(member, point) for member in group) == 1
        ]
        if candidates:
            max(candidates, key=lambda group: sum(_contains(group[0], p) for p in loop)).append(loop)
        else:
            groups.append([loop])
    return [
        [command for loop in group for command in (("M", *loop[0]), *(("L", *p) for p in loop[1:]), ("Z",))]
        for group in groups
    ]
