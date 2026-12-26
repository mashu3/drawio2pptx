/** Finds where connectors jump over the ones that were drawn before them. */
import { styleNumber, type StyleValues } from "../data/shapes";
import { distance, distanceToSegment, type Point } from "../geom/polyline";
import { create, LineJumps, type Element as ModelElement } from "../model/model";

/** Points nearer to each other or to a line than this (px) are the same or on it. */
const TOLERANCE = 0.5;

const DEFAULT_JUMP_SIZE = 6;

interface Segment {
  start: Point;
  end: Point;
  before: Point | null; // Where the segment before it starts
  after: Point | null; // Where the segment after it ends
}

/** The straight lines of a path. Bends smaller than 1 px are left out. */
function getSegments(points: Point[]): Segment[] {
  const result: Segment[] = [];
  let before: Point | null = null;
  for (let index = 0; index < points.length - 1; index++) {
    const start = points[index];
    const isStraight = () => distanceToSegment(points[index + 1], start, points[index + 2], true) < 1;
    while (index < points.length - 2 && isStraight()) index++;
    result.push({ start, end: points[index + 1], before, after: points[index + 2] ?? null });
    before = start;
  }
  return result;
}

function isSame(first: Point, second: Point): boolean {
  return Math.abs(first[0] - second[0]) <= TOLERANCE && Math.abs(first[1] - second[1]) <= TOLERANCE;
}

/** Where a line jumps over another one. It does not where they only touch, or run on top of each other. */
function intersect(line: Segment, other: Segment): Point | null {
  const [[x1, y1], [x2, y2], [x3, y3], [x4, y4]] = [line.start, line.end, other.start, other.end];
  const divisor = (y4 - y3) * (x2 - x1) - (x4 - x3) * (y2 - y1);
  if (!divisor) return null;
  const part = ((x4 - x3) * (y1 - y3) - (y4 - y3) * (x1 - x3)) / divisor;
  const otherPart = ((x2 - x1) * (y1 - y3) - (y2 - y1) * (x1 - x3)) / divisor;
  if ([part, otherPart].some((value) => value < -1e-6 || value > 1 + 1e-6)) return null;
  const point: Point = [x1 + part * (x2 - x1), y1 + part * (y2 - y1)];
  if (isSame(point, line.start) || isSame(point, line.end)) return null;
  const isOnLine = (end: Point) => distanceToSegment(end, line.start, line.end, false) <= TOLERANCE;
  if (other.before && isOnLine(other.before) && isOnLine(other.start)) return null;
  if (other.after && isOnLine(other.end) && isOnLine(other.after)) return null;
  return point;
}

/** The points where a path crosses others, in the order of the path. */
function findJumps(points: Point[], others: Segment[]): Point[] {
  return getSegments(points).flatMap((line) => {
    const found: Point[] = [];
    for (const other of others) {
      const point = intersect(line, other);
      if (point && !found.some((known) => isSame(point, known))) found.push(point);
    }
    return found.sort((a, b) => distance(line.start, a) - distance(line.start, b));
  });
}

/** The layer that a cell is on: its ancestor below the root of the page. */
function getLayer(cell: Element, byId: Map<string | null, Element>): Element {
  const seen = new Set([cell]);
  for (;;) {
    const parent = byId.get(cell.getAttribute("parent"));
    if (!parent || seen.has(parent) || parent.getAttribute("parent") === null) return cell;
    seen.add(parent);
    cell = parent;
  }
}

/** Set the jumps of connectors. The items are in the order they are drawn, and the lines are styles and paths. */
export function addLineJumps(
  items: [cell: Element, elements: ModelElement[]][], lines: Map<Element, [values: StyleValues, path: Point[]]>,
  cells: Element[],
): void {
  if ([...lines.values()].every(([values]) => (values.jumpStyle ?? "none") === "none")) return;
  const byId = new Map(cells.map((cell) => [cell.getAttribute("id"), cell]));
  const drawn: [cell: Element, segments: Segment[]][] = [];
  for (const [cell, elements] of items) {
    const [values, path] = lines.get(cell) ?? [{} as StyleValues, []];
    // Curves neither jump nor are jumped over
    if (!path.length || values.curved === "1") continue;
    if ((values.jumpStyle ?? "none") !== "none") {
      const layer = values.jumpLayers === "0" ? getLayer(cell, byId) : null;
      const others = drawn.filter(([other]) => !layer || getLayer(other, byId) === layer);
      const points = findJumps(path, others.flatMap(([, segments]) => segments));
      const size = (Math.trunc(styleNumber(values, "jumpSize", DEFAULT_JUMP_SIZE)) - 2) / 2 +
        styleNumber(values, "strokeWidth", 1);
      for (const element of elements) {
        if (points.length && size > 0 && element.type === "connector") {
          element.jumps = create(LineJumps, { kind: values.jumpStyle, size, points });
        }
      }
    }
    if (values.noJump !== "1") drawn.push([cell, getSegments(path)]);
  }
}
