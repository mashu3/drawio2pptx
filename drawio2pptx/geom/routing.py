"""
Routes of connectors: the points at which a line bends between two shapes.

draw.io stores only the waypoints a user has set and computes the rest of the path when it
draws a diagram. The functions here follow the same rules, so that lines take the same way.
"""
import heapq
import math
from typing import Dict, List, NamedTuple, Optional, Tuple

from .perimeter import Point, Rect

_VECTORS = {"west": (-1, 0), "north": (0, -1), "east": (1, 0), "south": (0, 1)}
_OPPOSITE = {"west": "east", "east": "west", "north": "south", "south": "north"}

# Size (px) of a message from a lifeline to itself
_SELF_CALL = 30.0


class End(NamedTuple):
    """One end of a connector: a shape, a fixed point, or a fixed point of a shape."""

    bounds: Optional[Rect]
    point: Optional[Point]
    allowed: str = ""  # Sides at which lines may be attached, e.g. "eastwest" (portConstraint)

    @property
    def area(self) -> Rect:
        """Where the line may leave: the fixed point if there is one, else the whole shape."""
        return Rect(*self.point, 0, 0) if self.point is not None else self.bounds


def _swap(rect: Rect) -> Rect:
    return Rect(rect.y, rect.x, rect.h, rect.w)


def _inside(rect: Rect, x: float, y: float) -> bool:
    return rect.x <= x <= rect.right and rect.y <= y <= rect.bottom


def elbow_bends(
    source: End, target: End, waypoint: Optional[Point], vertical: bool, forced: bool = False
) -> List[Point]:
    """
    Bends of an elbow connector. Its middle segment goes through the waypoint, or lies halfway
    between the shapes. "vertical" asks for a line that runs up or down first (elbow=vertical).
    It is ignored where the other direction fits better, unless it is forced.
    """
    if not forced and source.bounds is not None and target.bounds is not None:
        s, t = source.bounds, target.bounds
        if waypoint is not None:
            x, y = waypoint
            beside = x < min(s.x, t.x) or x > max(s.right, t.right)
            above_or_below = y < min(s.y, t.y) or y > max(s.bottom, t.bottom)
        else:
            above_or_below = max(s.x, t.x) == min(s.right, t.right)
            beside = not above_or_below and max(s.y, t.y) == min(s.bottom, t.bottom)
        vertical = not beside and (above_or_below or vertical)

    # Computed for a line that runs sideways first; the other case swaps x and y
    a, b = source.area, target.area
    if vertical:
        a, b = _swap(a), _swap(b)
        waypoint = waypoint and (waypoint[1], waypoint[0])
    if waypoint is not None:
        x, y = waypoint
        y1 = y if a.y <= y <= a.bottom else a.center[1]
        y2 = y if b.y <= y <= b.bottom else b.center[1]
    else:
        x, y = round((max(a.x, b.x) + min(a.right, b.right)) / 2), (max(a.y, b.y) + min(a.bottom, b.bottom)) / 2
        y1, y2 = a.center[1], b.center[1]

    def free(level: float) -> bool:
        return not _inside(a, x, level) and not _inside(b, x, level)

    bends = [(x, level) for level in (y1, y2) if free(level)]
    if len(bends) < 2 and (waypoint is None or (not bends and free(y))):
        bends.append((x, y))
    return [(level, position) for position, level in bends] if vertical else bends


def segment_bends(source: End, target: End) -> List[Point]:
    """Bends of a segment connector without waypoints: straight, or with one corner at the height of its start."""
    (x1, y1), box = source.area.center, target.area
    corner = (box.center[0], y1)
    if box.y <= y1 <= box.bottom or (source.point is None and _inside(source.bounds, *corner)):
        return []
    return [corner] if abs(corner[0] - x1) > 1e-6 else []


def isometric_bends(source: End, target: End, waypoint: Optional[Point], vertical: bool) -> List[Point]:
    """Bends of a line that follows the axes of an isometric drawing, which rise by 30 degrees to both sides."""
    (x1, y1), (x2, y2) = source.area.center, target.area.center
    middle = waypoint or ((x1 + x2) / 2, (y1 + y2) / 2)
    cos, sin = math.cos(math.radians(30)), 0.5

    def steps(start: Point, end: Point) -> Tuple[Point, Point]:
        """The two steps along the axes that lead from one point to another."""
        dx, dy = end[0] - start[0], end[1] - start[1]
        rightwards, leftwards = (dx / cos - dy / sin) / 2, (-dx / cos - dy / sin) / 2
        first, second = (rightwards * cos, -rightwards * sin), (-leftwards * cos, -leftwards * sin)
        return (second, first) if vertical else (first, second)

    result = [(x1, y1)]
    for dx, dy in steps((x1, y1), middle):
        result.append((result[-1][0] + dx, result[-1][1] + dy))
    dx, dy = steps(middle, (x2, y2))[1]
    return [*result[1:], (result[-1][0] + dx, result[-1][1] + dy)]


def message_bends(source: End, target: End, waypoints: List[Point], right: Optional[float]) -> List[Point]:
    """
    The bends of a message in a sequence diagram: a horizontal line, or a way out and back if both
    ends are at the same lifeline. "right" is where the line leaves this one.
    """
    if right is not None and len(waypoints) < 3:
        y1 = source.point[1] if source.point else waypoints[0][1] if waypoints else source.bounds.center[1]
        y2 = target.point[1] if target.point else waypoints[1][1] if len(waypoints) > 1 else y1 + _SELF_CALL
        x = waypoints[0][0] if waypoints else right + _SELF_CALL
        return [(x, y1), (x, y2)]
    if len(waypoints) > 1 or (source.point and target.point):
        return list(waypoints)
    a, b = source.area, target.area
    top, bottom = max(a.y, b.y), min(a.bottom, b.bottom)
    if top > bottom:
        return []
    level = waypoints[0][1] if waypoints else (a.center[1] + b.center[1]) / 2
    return [((max(a.x, b.x) + min(a.right, b.right)) / 2, min(bottom, max(top, level)))]


def waypoint_bends(source: End, target: End, waypoints: List[Point]) -> List[Point]:
    """
    Bends of an orthogonal connector with waypoints. Each waypoint sets only the position of the
    next segment, in turns its height (y) and its horizontal position (x).
    """
    hints = [list(point) for point in waypoints]
    for hint, end in ((hints[0], source), (hints[-1], target)):
        for axis in (0, 1):
            if end.point is not None and abs(hint[axis] - end.point[axis]) < 1:
                hint[axis] = end.point[axis]

    def aligned(end: End, hint: List[float]) -> Tuple[bool, bool]:
        """Can the line reach the hint from this end in a straight horizontal / vertical line?"""
        area = end.area
        return area.y <= hint[1] <= area.bottom, area.x <= hint[0] <= area.right

    first = hints[0]
    horizontal = True
    level, upright = aligned(source, first)
    if level != upright:
        horizontal = level
    else:
        last = hints[-1]
        if level and source.point is not None:
            hints = hints[1:]
        level, upright = aligned(target, last)
        if level or upright:
            horizontal = level if level and upright or len(hints) % 2 == 0 else upright

    def off_axis(end: End, hint: List[float]) -> bool:
        return not aligned(end, hint)[0 if horizontal else 1]

    path: List[Point] = []
    position = list(source.area.center)
    if off_axis(source, first):
        path.append((position[0], first[1]) if horizontal else (first[0], position[1]))
    position[1 if horizontal else 0] = first[1 if horizontal else 0]
    hint = first
    for hint in hints:
        horizontal = not horizontal
        position[1 if horizontal else 0] = hint[1 if horizontal else 0]
        path.append((position[0], position[1]))
    if off_axis(target, hint):
        end = target.area.center
        path.append((end[0], hint[1]) if horizontal else (hint[0], end[1]))

    while path and source.point is None and _inside(source.bounds, *path[0]):
        path.pop(0)
    while path and target.point is None and _inside(target.bounds, *path[-1]):
        path.pop()
    return path


def relation_bends(source: End, target: End, stub: float = 30) -> List[Point]:
    """Bends of an entity relation connector: a short horizontal piece at both ends and a straight line between."""
    boxes = [Rect(*end.point, 0, 0) if end.point else end.bounds for end in (source, target)]
    leftwards = [
        bool(source.bounds and target.bounds) and boxes[1].right < boxes[0].x,
        not target.bounds or boxes[0].right < boxes[1].x,
    ]
    for index, end in enumerate((source, target)):
        if end.point is None and end.allowed and not ("east" in end.allowed and "west" in end.allowed):
            leftwards[index] = end.allowed == "west"
    (x1, y1), (x2, y2) = (
        ((box.x - stub) if left else (box.right + stub), box.center[1]) for box, left in zip(boxes, leftwards)
    )
    if leftwards[0] == leftwards[1]:
        x = min(x1, x2) if leftwards[0] else max(x1, x2)
        return [(x, y1), (x, y2)]
    if (x1 < x2) == leftwards[0]:
        middle = (y1 + y2) / 2
        return [(x1, y1), (x1, middle), (x2, middle), (x2, y2)]
    return [(x1, y1), (x2, y2)]


def loop_bends(shape: Rect, waypoint: Optional[Point], direction: str = "west", size: float = 10) -> List[Point]:
    """
    Bends of a connector from a shape to itself: a small loop beside the shape, or one through the waypoint.

    The direction is the one draw.io uses: "west", the default, puts the loop on the right.
    """
    center_x, center_y = shape.center
    if waypoint is not None and _inside(shape, *waypoint):
        waypoint = None
    if waypoint is not None and shape.x <= waypoint[0] <= shape.right:
        reach = max(abs(center_x - waypoint[0]), 0.0 if direction in ("north", "south") else size)
        return [(center_x - reach, waypoint[1]), (center_x + reach, waypoint[1])]
    if waypoint is not None:
        reach = max(abs(center_y - waypoint[1]), size)
        return [(waypoint[0], center_y - reach), (waypoint[0], center_y + reach)]
    if direction in ("north", "south"):
        y = shape.y - 2 * size if direction == "north" else shape.bottom + 2 * size
        return [(center_x - size, y), (center_x + size, y)]
    x = shape.x - 2 * size if direction == "east" else shape.right + 2 * size
    return [(x, center_y - size), (x, center_y + size)]


def _sides(source: End, target: End) -> List[str]:
    """The sides at which an orthogonal connector without waypoints leaves and enters."""
    boxes = [end.bounds or Rect(*end.point, 1, 1) for end in (source, target)]
    s, t = boxes
    left, right = s.x - t.right, t.x - s.right
    above, below = s.y - t.bottom, t.y - s.bottom
    sideways = "west" if left >= right else "east"
    upright = "north" if above >= below else "south"
    apart_sideways, apart_upright = max(left, right) > 0, max(above, below) > 0

    def permitted(end: End, *options: str) -> bool:
        return not end.allowed or any(side in end.allowed for side in options)

    if apart_sideways and apart_upright:
        if permitted(source, "east", "west") and permitted(target, "north", "south"):
            sides = [sideways, _OPPOSITE[upright]]
        else:
            sides = [upright, _OPPOSITE[sideways]]
    elif apart_sideways:
        sides = [sideways, _OPPOSITE[sideways]]
    else:
        sides = [upright, _OPPOSITE[upright]]
    facing = ((sideways, upright), (_OPPOSITE[sideways], _OPPOSITE[upright]))
    for index, (end, box) in enumerate(zip((source, target), boxes)):
        if not permitted(end, sides[index]):
            options = [*facing[index], *(_OPPOSITE[side] for side in facing[index])]
            sides[index] = next((side for side in options if permitted(end, side)), sides[index])
        if end.bounds is None or end.point is None:
            continue
        x, y = end.point
        for side, distance in (
            ("north", y - box.y), ("south", y - box.bottom), ("west", x - box.x), ("east", x - box.right),
        ):
            if abs(distance) <= 1:
                sides[index] = side
                break
    return sides


def orthogonal_bends(source: End, target: End, buffers: Tuple[float, float] = (20, 20)) -> List[Point]:
    """
    Bends of an orthogonal connector without waypoints: the way with the fewest bends that keeps
    the given distances (buffers) from the source and the target.
    """
    start, end = source.area.center, target.area.center
    if math.dist(start, end) < sum(buffers):
        if source.point is not None and target.point is not None:
            return [(end[0], start[1])]
        if abs(start[0] - end[0]) < 1 or abs(start[1] - end[1]) < 1:
            return []

    sides = _sides(source, target)
    boxes, starts, stubs = [], [], []
    for terminal, side, buffer in zip((source, target), sides, buffers):
        box = terminal.bounds or terminal.area
        dx, dy = _VECTORS[side]
        x, y = terminal.point or box.center
        start = (x if dy else (box.x if dx < 0 else box.right), y if dx else (box.y if dy < 0 else box.bottom))
        boxes.append(box)
        starts.append(start)
        stubs.append((start[0] + dx * buffer, start[1] + dy * buffer))
    s, t = boxes
    grown = [box.grow(buffer) for box, buffer in zip(boxes, buffers)]

    # Lines on which segments may run: past the shapes, through the ends and halfway between
    halfway: List[List[float]] = [[], []]
    for axis, (low_s, high_s, low_t, high_t) in enumerate(
        ((s.x, s.right, t.x, t.right), (s.y, s.bottom, t.y, t.bottom))
    ):
        for low, high, near, far in ((high_s, low_t, buffers[0], buffers[1]), (high_t, low_s, buffers[1], buffers[0])):
            if high > low:
                spare = high - low - near - far
                halfway[axis].append(low + near + spare / 2 if spare >= 0 else low + (high - low) * near / (near + far))
    xs = sorted({p[0] for p in starts + stubs} | {v for g in grown for v in (g.x, g.right)} | set(halfway[0]))
    ys = sorted({p[1] for p in starts + stubs} | {v for g in grown for v in (g.y, g.bottom)} | set(halfway[1]))

    def crosses(box: Rect, a: Point, b: Point) -> bool:
        return (min(a[0], b[0]) < box.right - 0.01 and max(a[0], b[0]) > box.x + 0.01
                and min(a[1], b[1]) < box.bottom - 0.01 and max(a[1], b[1]) > box.y + 0.01)

    def cost(a: Point, b: Point, axis: int) -> float:
        length = abs(a[0] - b[0]) + abs(a[1] - b[1])
        total = length
        total += sum(2000 + 10 * length for box in boxes if crosses(box, a, b))
        total += sum(3 * length for box in grown if crosses(box, a, b))
        if a[1 - axis] not in halfway[1 - axis]:
            total += 0.01 * length
        return total

    # Shortest path (Dijkstra) over the crossings of these lines; each bend counts as 200 px
    begin = (xs.index(starts[0][0]), ys.index(starts[0][1]), sides[0])
    goal = (xs.index(starts[1][0]), ys.index(starts[1][1]), _OPPOSITE[sides[1]])
    best: Dict[tuple, float] = {begin: 0.0}
    previous: Dict[tuple, tuple] = {}
    queue = [(0.0, begin)]
    while queue:
        spent, state = heapq.heappop(queue)
        if state == goal:
            break
        if spent > best[state]:
            continue
        i, j, side = state
        for turn, (dx, dy) in _VECTORS.items():
            if turn == _OPPOSITE[side] or not (0 <= i + dx < len(xs) and 0 <= j + dy < len(ys)):
                continue
            if turn != side and state == begin:
                continue
            following = (i + dx, j + dy, turn)
            price = spent + cost((xs[i], ys[j]), (xs[i + dx], ys[j + dy]), 0 if dx else 1) + (200 if turn != side else 0)
            if price < best.get(following, math.inf):
                best[following] = price
                previous[following] = state
                heapq.heappush(queue, (price, following))
    if goal not in best:
        return []
    states = [goal]
    while states[-1] != begin:
        states.append(previous[states[-1]])
    states.reverse()
    return [(xs[a[0]], ys[a[1]]) for a, b in zip(states, states[1:]) if a[2] != b[2]]


def tidy(points: List[Point]) -> List[Point]:
    """Drop bends that are closer than 1 px to the point before, or that lie on a straight line."""
    path = list(points[:1])
    for point in points[1:-1]:
        if math.dist(path[-1], point) >= 1:
            path.append(point)
    while len(path) > 1 and math.dist(path[-1], points[-1]) < 1:
        path.pop()
    path.append(points[-1])
    index = 1
    while index < len(path) - 1:
        (ax, ay), (bx, by), (cx, cy) = path[index - 1:index + 2]
        straight = (ax == bx == cx and (by - ay) * (cy - by) >= 0) or (ay == by == cy and (bx - ax) * (cx - bx) >= 0)
        if straight:
            del path[index]
        else:
            index += 1
    return path
