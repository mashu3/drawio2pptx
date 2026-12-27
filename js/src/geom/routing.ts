/**
 * Routes of connectors: the points at which a line bends between two shapes.
 *
 * draw.io stores only the waypoints a user has set and computes the rest of the path when it
 * draws a diagram. The functions here follow the same rules, so that lines take the same way.
 */
import { round } from "../numbers";
import { distance, type Point } from "./polyline";
import { Rect } from "./rect";

type Side = "west" | "north" | "east" | "south";
const SIDES: Side[] = ["west", "north", "east", "south"];
const VECTORS: Record<Side, Point> = { west: [-1, 0], north: [0, -1], east: [1, 0], south: [0, 1] };
const OPPOSITE: Record<Side, Side> = { west: "east", east: "west", north: "south", south: "north" };

/** One end of a connector: a shape, a fixed point, or a fixed point of a shape. */
export class End {
  constructor(
    readonly bounds: Rect | null,
    readonly point: Point | null,
    /** Sides at which lines may be attached, e.g. "eastwest" (portConstraint). */
    readonly allowed = "",
  ) {}

  /** Where the line may leave: the fixed point if there is one, else the whole shape. */
  get area(): Rect {
    return this.point ? new Rect(...this.point, 0, 0) : this.bounds!;
  }

  /** The shape, or the fixed point if there is none. */
  get box(): Rect {
    return this.bounds ?? this.area;
  }
}

/** Size (px) of a message from a lifeline to itself. */
const SELF_CALL = 30;

function swap(rect: Rect): Rect {
  return new Rect(rect.y, rect.x, rect.h, rect.w);
}

/**
 * Bends of an elbow connector. Its middle segment goes through the waypoint, or lies halfway
 * between the shapes. "vertical" asks for a line that runs up or down first (elbow=vertical).
 * It is ignored where the other direction fits better, unless it is forced.
 */
export function elbowBends(
  source: End, target: End, waypoint: Point | null, vertical: boolean, isForced = false,
): Point[] {
  if (!isForced && source.bounds && target.bounds) {
    const [s, t] = [source.bounds, target.bounds];
    let beside: boolean;
    let aboveOrBelow: boolean;
    if (waypoint) {
      const [x, y] = waypoint;
      beside = x < Math.min(s.x, t.x) || x > Math.max(s.right, t.right);
      aboveOrBelow = y < Math.min(s.y, t.y) || y > Math.max(s.bottom, t.bottom);
    } else {
      aboveOrBelow = Math.max(s.x, t.x) === Math.min(s.right, t.right);
      beside = !aboveOrBelow && Math.max(s.y, t.y) === Math.min(s.bottom, t.bottom);
    }
    vertical = !beside && (aboveOrBelow || vertical);
  }

  // Computed for a line that runs sideways first; the other case swaps x and y
  let [a, b] = [source.area, target.area];
  if (vertical) {
    [a, b] = [swap(a), swap(b)];
    waypoint = waypoint && [waypoint[1], waypoint[0]];
  }
  let [x, y, y1, y2] = [0, 0, a.center[1], b.center[1]];
  if (waypoint) {
    [x, y] = waypoint;
    if (a.y <= y && y <= a.bottom) y1 = y;
    if (b.y <= y && y <= b.bottom) y2 = y;
  } else {
    x = round((Math.max(a.x, b.x) + Math.min(a.right, b.right)) / 2);
    y = (Math.max(a.y, b.y) + Math.min(a.bottom, b.bottom)) / 2;
  }
  const isFree = (level: number) => !a.contains(x, level) && !b.contains(x, level);
  const bends = [y1, y2].filter(isFree).map((level): Point => [x, level]);
  if (bends.length < 2 && (!waypoint || (!bends.length && isFree(y)))) bends.push([x, y]);
  return vertical ? bends.map(([position, level]): Point => [level, position]) : bends;
}

/** Bends of a segment connector without waypoints: straight, or with one corner at the height of its start. */
export function segmentBends(source: End, target: End): Point[] {
  const [[x1, y1], box] = [source.area.center, target.area];
  const corner: Point = [box.center[0], y1];
  if ((box.y <= y1 && y1 <= box.bottom) || (!source.point && source.bounds!.contains(...corner))) return [];
  return Math.abs(corner[0] - x1) > 1e-6 ? [corner] : [];
}

/** Bends of a line that follows the axes of an isometric drawing, which rise by 30 degrees to both sides. */
export function isometricBends(source: End, target: End, waypoint: Point | null, vertical: boolean): Point[] {
  const [start, end] = [source.area.center, target.area.center];
  const middle = waypoint ?? [(start[0] + end[0]) / 2, (start[1] + end[1]) / 2];
  const [cos, sin] = [Math.cos(Math.PI / 6), 0.5];
  /** The two steps along the axes that lead from one point to another. */
  const steps = (from: Point, to: Point): [Point, Point] => {
    const [dx, dy] = [to[0] - from[0], to[1] - from[1]];
    const [rightwards, leftwards] = [(dx / cos - dy / sin) / 2, (-dx / cos - dy / sin) / 2];
    const first: Point = [rightwards * cos, -rightwards * sin];
    const second: Point = [-leftwards * cos, -leftwards * sin];
    return vertical ? [second, first] : [first, second];
  };
  const result: Point[] = [];
  let [x, y] = start;
  for (const [dx, dy] of [...steps(start, middle), steps(middle, end)[1]]) {
    [x, y] = [x + dx, y + dy];
    result.push([x, y]);
  }
  return result;
}

/**
 * The bends of a message in a sequence diagram: a horizontal line, or a way out and back if both
 * ends are at the same lifeline. "right" is where the line leaves this one.
 */
export function messageBends(source: End, target: End, waypoints: Point[], right: number | null): Point[] {
  if (right !== null && waypoints.length < 3) {
    const y1 = source.point?.[1] ?? waypoints[0]?.[1] ?? source.bounds!.center[1];
    const y2 = target.point?.[1] ?? waypoints[1]?.[1] ?? y1 + SELF_CALL;
    const x = waypoints[0]?.[0] ?? right + SELF_CALL;
    return [[x, y1], [x, y2]];
  }
  if (waypoints.length > 1 || (source.point && target.point)) return waypoints;
  const [a, b] = [source.area, target.area];
  const [top, bottom] = [Math.max(a.y, b.y), Math.min(a.bottom, b.bottom)];
  if (top > bottom) return [];
  const level = waypoints[0]?.[1] ?? (a.center[1] + b.center[1]) / 2;
  return [[(Math.max(a.x, b.x) + Math.min(a.right, b.right)) / 2, Math.min(bottom, Math.max(top, level))]];
}

/**
 * Bends of an orthogonal connector with waypoints. Each waypoint sets only the position of the
 * next segment, in turns its height (y) and its horizontal position (x).
 */
export function waypointBends(source: End, target: End, waypoints: Point[]): Point[] {
  let hints = waypoints.map((point): Point => [...point]);
  for (const [hint, end] of [[hints[0], source], [hints[hints.length - 1], target]] as [Point, End][]) {
    for (const axis of [0, 1]) {
      if (end.point && Math.abs(hint[axis] - end.point[axis]) < 1) hint[axis] = end.point[axis];
    }
  }

  /** Can the line reach the hint from this end in a straight horizontal / vertical line? */
  const aligned = ({ area }: End, hint: Point): [boolean, boolean] => [
    area.y <= hint[1] && hint[1] <= area.bottom, area.x <= hint[0] && hint[0] <= area.right,
  ];

  const first = hints[0];
  let horizontal = true;
  let [level, upright] = aligned(source, first);
  if (level !== upright) {
    horizontal = level;
  } else {
    const last = hints[hints.length - 1];
    if (level && source.point) hints = hints.slice(1);
    [level, upright] = aligned(target, last);
    if (level || upright) horizontal = (level && upright) || hints.length % 2 === 0 ? level : upright;
  }
  const isOffAxis = (end: End, hint: Point) => !aligned(end, hint)[horizontal ? 0 : 1];

  const path: Point[] = [];
  const position: Point = [...source.area.center];
  if (isOffAxis(source, first)) path.push(horizontal ? [position[0], first[1]] : [first[0], position[1]]);
  position[horizontal ? 1 : 0] = first[horizontal ? 1 : 0];
  let hint = first;
  for (hint of hints) {
    horizontal = !horizontal;
    position[horizontal ? 1 : 0] = hint[horizontal ? 1 : 0];
    path.push([...position]);
  }
  if (isOffAxis(target, hint)) {
    const end = target.area.center;
    path.push(horizontal ? [end[0], hint[1]] : [hint[0], end[1]]);
  }

  while (path.length && !source.point && source.bounds!.contains(...path[0])) path.shift();
  while (path.length && !target.point && target.bounds!.contains(...path[path.length - 1])) path.pop();
  return path;
}

/** Bends of an entity relation connector: a short horizontal piece at both ends and a straight line between. */
export function relationBends(source: End, target: End, stub: number): Point[] {
  const [s, t] = [source, target].map(({ point, bounds }) => (point ? new Rect(...point, 0, 0) : bounds!));
  const [first, second] = ([
    [source, s, !!source.bounds && !!target.bounds && t.right < s.x],
    [target, t, !target.bounds || s.right < t.x],
  ] as [End, Rect, boolean][]).map(([end, box, usual]) => {
    const isForced = !end.point && end.allowed && !(end.allowed.includes("east") && end.allowed.includes("west"));
    const leftwards = isForced ? end.allowed === "west" : usual;
    return { x: leftwards ? box.x - stub : box.right + stub, y: box.center[1], leftwards };
  });
  const [x1, y1, x2, y2] = [first.x, first.y, second.x, second.y];
  if (first.leftwards === second.leftwards) {
    const x = first.leftwards ? Math.min(x1, x2) : Math.max(x1, x2);
    return [[x, y1], [x, y2]];
  }
  if (x1 < x2 === first.leftwards) {
    const middle = (y1 + y2) / 2;
    return [[x1, y1], [x1, middle], [x2, middle], [x2, y2]];
  }
  return [[x1, y1], [x2, y2]];
}

/**
 * Bends of a connector from a shape to itself: a small loop beside the shape, or one through the waypoint.
 *
 * The direction is the one draw.io uses: "west", the default, puts the loop on the right.
 */
export function loopBends(shape: Rect, waypoint: Point | null, direction: string, size: number): Point[] {
  const [centerX, centerY] = shape.center;
  const upright = direction === "north" || direction === "south";
  if (waypoint && !shape.contains(...waypoint)) {
    const [x, y] = waypoint;
    if (shape.x <= x && x <= shape.right) {
      const reach = Math.max(Math.abs(centerX - x), upright ? 0 : size);
      return [[centerX - reach, y], [centerX + reach, y]];
    }
    const reach = Math.max(Math.abs(centerY - y), size);
    return [[x, centerY - reach], [x, centerY + reach]];
  }
  if (upright) {
    const y = direction === "north" ? shape.y - 2 * size : shape.bottom + 2 * size;
    return [[centerX - size, y], [centerX + size, y]];
  }
  const x = direction === "east" ? shape.x - 2 * size : shape.right + 2 * size;
  return [[x, centerY - size], [x, centerY + size]];
}

/** The sides at which an orthogonal connector without waypoints leaves and enters. */
function findSides(source: End, target: End): [Side, Side] {
  const boxes = [source, target].map((end) => end.bounds ?? new Rect(...end.point!, 1, 1));
  const [s, t] = boxes;
  const [left, right] = [s.x - t.right, t.x - s.right];
  const [above, below] = [s.y - t.bottom, t.y - s.bottom];
  const sideways: Side = left >= right ? "west" : "east";
  const upright: Side = above >= below ? "north" : "south";
  const apartSideways = Math.max(left, right) > 0;
  const apartUpright = Math.max(above, below) > 0;
  const isPermitted = (end: End, ...options: Side[]) =>
    !end.allowed || options.some((side) => end.allowed.includes(side));

  let sides: [Side, Side];
  if (apartSideways && apartUpright) {
    const sidewaysFirst = isPermitted(source, "east", "west") && isPermitted(target, "north", "south");
    sides = sidewaysFirst ? [sideways, OPPOSITE[upright]] : [upright, OPPOSITE[sideways]];
  } else if (apartSideways) {
    sides = [sideways, OPPOSITE[sideways]];
  } else {
    sides = [upright, OPPOSITE[upright]];
  }
  const facing: Side[][] = [[sideways, upright], [OPPOSITE[sideways], OPPOSITE[upright]]];
  for (const [index, end] of [source, target].entries()) {
    const box = boxes[index];
    if (!isPermitted(end, sides[index])) {
      const options = [...facing[index], ...facing[index].map((side) => OPPOSITE[side])];
      sides[index] = options.find((side) => isPermitted(end, side)) ?? sides[index];
    }
    if (!end.bounds || !end.point) continue;
    const [x, y] = end.point;
    const distances: [Side, number][] = [
      ["north", y - box.y], ["south", y - box.bottom], ["west", x - box.x], ["east", x - box.right],
    ];
    sides[index] = distances.find(([, value]) => Math.abs(value) <= 1)?.[0] ?? sides[index];
  }
  return sides;
}

/** A place on the way: the crossing of two lines, and the direction in which the way got there. */
interface State {
  i: number;
  j: number;
  side: Side;
}

function sortedUnique(values: number[]): number[] {
  return [...new Set(values)].sort((a, b) => a - b);
}

function compareStates(a: [number, State], b: [number, State]): number {
  return a[0] - b[0] || a[1].i - b[1].i || a[1].j - b[1].j || (a[1].side < b[1].side ? -1 : Number(a[1].side > b[1].side));
}

/**
 * Bends of an orthogonal connector without waypoints: the way with the fewest bends that keeps
 * the given distances (buffers) from the source and the target.
 */
export function orthogonalBends(source: End, target: End, buffers: [number, number]): Point[] {
  const [from, to] = [source.area.center, target.area.center];
  if (distance(from, to) < buffers[0] + buffers[1]) {
    if (source.point && target.point) return [[to[0], from[1]]];
    if (Math.abs(from[0] - to[0]) < 1 || Math.abs(from[1] - to[1]) < 1) return [];
  }

  const sides = findSides(source, target);
  const boxes = [source.box, target.box];
  const starts: Point[] = [];
  const stubs: Point[] = [];
  for (const [index, end] of [source, target].entries()) {
    const box = boxes[index];
    const [dx, dy] = VECTORS[sides[index]];
    const [x, y] = end.point ?? box.center;
    const start: Point = [dy ? x : dx < 0 ? box.x : box.right, dx ? y : dy < 0 ? box.y : box.bottom];
    starts.push(start);
    stubs.push([start[0] + dx * buffers[index], start[1] + dy * buffers[index]]);
  }
  const [s, t] = boxes;
  const grown = boxes.map((box, index) => box.grow(buffers[index]));

  // Lines on which segments may run: past the shapes, through the ends and halfway between
  const halfway = [[s.x, s.right, t.x, t.right], [s.y, s.bottom, t.y, t.bottom]].map(([lowS, highS, lowT, highT]) => {
    const [near, far] = buffers;
    const levels: number[] = [];
    for (const [low, high, a, b] of [[highS, lowT, near, far], [highT, lowS, far, near]]) {
      if (high <= low) continue;
      const spare = high - low - a - b;
      levels.push(spare >= 0 ? low + a + spare / 2 : low + ((high - low) * a) / (a + b));
    }
    return levels;
  });
  const points = [...starts, ...stubs];
  const xs = sortedUnique([...points.map(([x]) => x), ...grown.flatMap((box) => [box.x, box.right]), ...halfway[0]]);
  const ys = sortedUnique([...points.map(([, y]) => y), ...grown.flatMap((box) => [box.y, box.bottom]), ...halfway[1]]);

  const isCrossed = (box: Rect, a: Point, b: Point) =>
    Math.min(a[0], b[0]) < box.right - 0.01 && Math.max(a[0], b[0]) > box.x + 0.01 &&
    Math.min(a[1], b[1]) < box.bottom - 0.01 && Math.max(a[1], b[1]) > box.y + 0.01;

  const costOf = (a: Point, b: Point, axis: 0 | 1): number => {
    const length = Math.abs(a[0] - b[0]) + Math.abs(a[1] - b[1]);
    const count = (areas: Rect[]) => areas.filter((area) => isCrossed(area, a, b)).length;
    const total = length + count(boxes) * (2000 + 10 * length) + count(grown) * 3 * length;
    return halfway[1 - axis].includes(a[1 - axis]) ? total : total + 0.01 * length;
  };

  // Shortest path (Dijkstra) over the crossings of these lines; each bend counts as 200 px
  const nameOf = ({ i, j, side }: State) => `${i} ${j} ${side}`;
  const begin: State = { i: xs.indexOf(starts[0][0]), j: ys.indexOf(starts[0][1]), side: sides[0] };
  const goal: State = { i: xs.indexOf(starts[1][0]), j: ys.indexOf(starts[1][1]), side: OPPOSITE[sides[1]] };
  const best = new Map([[nameOf(begin), 0]]);
  const previous = new Map<string, State>();
  const queue: [number, State][] = [[0, begin]]; // sorted, the cheapest one last
  while (queue.length) {
    const [spent, state] = queue.pop()!;
    if (nameOf(state) === nameOf(goal)) break;
    if (spent > best.get(nameOf(state))!) continue;
    const { i, j, side } = state;
    for (const turn of SIDES) {
      const [dx, dy] = VECTORS[turn];
      if (turn === OPPOSITE[side] || !(i + dx in xs) || !(j + dy in ys)) continue;
      if (turn !== side && nameOf(state) === nameOf(begin)) continue;
      const following: State = { i: i + dx, j: j + dy, side: turn };
      const cost = costOf([xs[i], ys[j]], [xs[i + dx], ys[j + dy]], dx ? 0 : 1);
      const price = spent + cost + (turn !== side ? 200 : 0);
      if (price < (best.get(nameOf(following)) ?? Infinity)) {
        best.set(nameOf(following), price);
        previous.set(nameOf(following), state);
        const entry: [number, State] = [price, following];
        const place = queue.findLastIndex((other) => compareStates(other, entry) > 0);
        queue.splice(place + 1, 0, entry);
      }
    }
  }
  if (!best.has(nameOf(goal))) return [];
  const bends: Point[] = [];
  let state = goal;
  while (nameOf(state) !== nameOf(begin)) {
    const before = previous.get(nameOf(state))!;
    if (before.side !== state.side) bends.unshift([xs[before.i], ys[before.j]]);
    state = before;
  }
  return bends;
}

/** Drop bends that are closer than 1 px to the point before, or that lie on a straight line. */
export function tidy(points: Point[]): Point[] {
  const last = points[points.length - 1];
  const path = points.slice(0, 1);
  for (const point of points.slice(1, -1)) {
    if (distance(path[path.length - 1], point) >= 1) path.push(point);
  }
  while (path.length > 1 && distance(path[path.length - 1], last) < 1) path.pop();
  path.push(last);
  let index = 1;
  while (index < path.length - 1) {
    const [[ax, ay], [bx, by], [cx, cy]] = path.slice(index - 1, index + 2);
    const isStraight =
      (ax === bx && bx === cx && (by - ay) * (cy - by) >= 0) || (ay === by && by === cy && (bx - ax) * (cx - bx) >= 0);
    if (isStraight) path.splice(index, 1);
    else index += 1;
  }
  return path;
}
