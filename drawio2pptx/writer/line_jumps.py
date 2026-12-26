"""
Draws the places where a connector jumps over others.
"""
import math
from typing import List, Sequence, Tuple

from ..geom.polyline import distance_to_segment, path_segments
from ..model.intermediate import LineJumps

Point = Tuple[float, float]

# How much higher than wide the control points of an arc are
_ARC_HEIGHT = 1.3


def _add_jumps(points: Sequence[Point], jumps: LineJumps) -> List[Tuple[Point, bool]]:
    """The points of a path together with its jumps, and which ones are jumps."""
    segments = list(zip(points, points[1:]))
    by_segment: List[List[Point]] = [[] for _ in segments]
    current = 0
    for jump in jumps.points:
        # They are in the order of the path
        current = min(range(current, len(segments)), key=lambda index: distance_to_segment(jump, *segments[index]))
        by_segment[current].append(jump)
    result = [(points[0], False)]
    for (_, end), found in zip(segments, by_segment):
        result += [*((jump, True) for jump in found), (end, False)]
    return result


def _is_upside_down(x: float, y: float) -> bool:
    """Jumps are above lines and on the right of vertical ones, whatever the direction of the line is."""
    x, y = math.floor(x + 0.5), math.floor(y + 0.5)
    return x < 0 or x == 0 and y <= 0


def jump_paths(points: Sequence[Point], jumps: LineJumps, corner_radius: float) -> List[List[Tuple[Point, ...]]]:
    """
    The paths of a line with jumps. A gap starts a new one.

    Each has its start, and then the lines, quadratic and cubic curves that follow, with their control points and end.
    """
    size, routed = jumps.size, _add_jumps(points, jumps)
    corner = points[0]
    paths: List[List[Tuple[Point, ...]]] = [[(corner,)]]
    part = [corner]  # Of the line since the last jump
    for index, (point, is_jump) in enumerate(routed[1:], 1):
        distance = math.dist(corner, point)
        if not is_jump or distance <= size or math.dist(point, routed[index + 1][0]) <= size:
            part.append(point)  # There is no room for a jump
            corner = point
            continue
        dx, dy = ((point[axis] - corner[axis]) * size / distance for axis in (0, 1))
        start, end = (point[0] - dx, point[1] - dy), (point[0] + dx, point[1] + dy)
        paths[-1] += path_segments([*part, start], False, False, corner_radius)
        part = [end]
        side = -1 if _is_upside_down(dx, dy) else 1
        if jumps.kind == "arc":
            side *= _ARC_HEIGHT
        up = (dy * side, -dx * side)
        tops = [(x + up[0], y + up[1]) for x, y in (start, end)]
        if jumps.kind == "arc":
            paths[-1].append((*tops, end))
        elif jumps.kind == "sharp":
            paths[-1] += [(tops[0],), (tops[1],), (end,)]
        else:
            if jumps.kind == "line":
                paths += [[((x - up[0], y - up[1]),), (top,)] for (x, y), top in zip((start, end), tops)]
            paths.append([(end,)])
    paths[-1] += path_segments(part, False, False, corner_radius)
    return paths
