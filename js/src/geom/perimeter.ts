/** Points on the outline of a shape, where connectors start and end. */
import { lookup } from "../data/lookup";
import { shapeSize, slantSize, styleNumber, type StyleValues } from "../data/shapes";
import { modulo } from "../numbers";
import { distance, middleOf, type Point } from "./polyline";
import { Rect } from "./rect";

/** What the ends of connectors depend on: the bounds of a shape, its type and its draw.io style. */
export interface Outline {
  area: Rect;
  shapeType: string;
  style: StyleValues;
  /** The path of a connector that others end at. They end at its middle. */
  line: Point[];
}

/** The outline of a connector, for connectors that end at it. */
export function outlineOfLine(points: Point[]): Outline {
  return { area: rectAround(points), shapeType: "rectangle", style: {}, line: points };
}

/** Rotate a point clockwise (y points down) around a center. */
export function rotate(point: Point, degrees: number, center: Point): Point {
  if (modulo(degrees, 360) === 0) return point;
  const angle = (degrees * Math.PI) / 180;
  const [cos, sin] = [Math.cos(angle), Math.sin(angle)];
  const [dx, dy] = [point[0] - center[0], point[1] - center[1]];
  return [center[0] + dx * cos - dy * sin, center[1] + dx * sin + dy * cos];
}

/** How far shapes are turned by their direction. */
const ANGLES: Record<string, number> = { north: 270, south: 90, west: 180 };

/** The smallest rectangle around some points. */
function rectAround(points: Point[]): Rect {
  const [xs, ys] = [points.map(([x]) => x), points.map(([, y]) => y)];
  const [left, top] = [Math.min(...xs), Math.min(...ys)];
  return new Rect(left, top, Math.max(...xs) - left, Math.max(...ys) - top);
}

/** The bounds of a shape on the page, which are larger if it is rotated. */
export function turnedBounds(shape: Outline): Rect {
  const rotation = styleNumber(shape.style, "rotation", 0);
  const b = shape.area;
  if (modulo(rotation, 180) === 0) return b;
  const corners: Point[] = [[b.x, b.y], [b.right, b.y], [b.right, b.bottom], [b.x, b.bottom]];
  return rectAround(corners.map((corner) => rotate(corner, rotation, b.center)));
}

type Kind =
  | "rect" | "ellipse" | "rhombus" | "triangle" | "parallelogram" | "trapezoid" | "hexagon" | "step" | "callout"
  | "center" // lines run to the center
  | "orthogonal" // a rectangle where lines never slant if possible
  | "bar" // lines run to the line in its middle
  | "lifeline"; // lines run to the line below its head

const KINDS: Kind[] = [
  "ellipse", "rhombus", "triangle", "parallelogram", "trapezoid", "hexagon", "step", "callout", "lifeline",
  "orthogonal",
];

function outlineKind(shape: Outline): Kind {
  const name = shape.style.perimeter;
  if (name) {
    const kind = name.replaceAll("Perimeter2", "").replaceAll("Perimeter", "");
    if (kind === "none" || kind === "center") return "center";
    if (kind === "backbone") return "bar";
    return KINDS.find((item) => item === kind) ?? "rect";
  }
  const shapeType = shape.shapeType.toLowerCase();
  if (shapeType.includes("parallelogram") || shapeType.endsWith("data")) return "parallelogram";
  if (shapeType.includes("rhombus")) return "rhombus";
  if (shapeType === "triangle") return "triangle";
  if (shapeType.includes("ellipse") || shapeType.includes("circle")) return "ellipse";
  return "rect";
}

function cornersOf(kind: Kind, style: StyleValues, b: Rect): Point[] {
  const turn = lookup(ANGLES, style.direction ?? "");
  const [cx, cy] = b.center;
  if (turn && kind !== "rect") {
    // The shape is laid out in the frame it has before it is turned
    if (turn !== 180) b = new Rect(cx - b.h / 2, cy - b.w / 2, b.h, b.w);
    return cornersOf(kind, { ...style, direction: "east" }, b).map((corner) => rotate(corner, turn, [cx, cy]));
  }
  if (kind === "rhombus") return [[cx, b.y], [b.right, cy], [cx, b.bottom], [b.x, cy]];
  if (kind === "triangle") return [[b.x, b.y], [b.right, cy], [b.x, b.bottom]];
  const cut = slantSize(kind, style, b.w) ?? 0;
  if (kind === "parallelogram") {
    return [[b.x + cut, b.y], [b.right, b.y], [b.right - cut, b.bottom], [b.x, b.bottom]];
  }
  if (kind === "trapezoid") {
    return [[b.x + cut, b.y], [b.right - cut, b.y], [b.right, b.bottom], [b.x, b.bottom]];
  }
  if (kind === "step") {
    return [
      [b.x, b.y], [b.right - cut, b.y], [b.right, cy], [b.right - cut, b.bottom], [b.x, b.bottom], [b.x + cut, cy],
    ];
  }
  if (kind === "hexagon") {
    return [
      [b.x + cut, b.y], [b.right - cut, b.y], [b.right, cy],
      [b.right - cut, b.bottom], [b.x + cut, b.bottom], [b.x, cy],
    ];
  }
  return [[b.x, b.y], [b.right, b.y], [b.right, b.bottom], [b.x, b.bottom]];
}

/** The body of a callout without its tail, and the corners of both together. */
function calloutOf(style: StyleValues, b: Rect): [Rect, Point[]] {
  const [center, angle] = [b.center, lookup(ANGLES, style.direction ?? "") ?? 0];
  const frame = angle % 180 ? new Rect(center[0] - b.h / 2, center[1] - b.w / 2, b.h, b.w) : b;
  const limit = (name: string, most: number) => Math.max(0, Math.min(most, shapeSize("callout", style, name)));
  const [left, tip] = [frame.x + frame.w * limit("position", 1), frame.x + frame.w * limit("position2", 1)];
  const right = Math.min(frame.right, left + limit("base", frame.w));
  const level = frame.bottom - limit("size", frame.h);
  const corners = ([
    [frame.x, frame.y], [frame.right, frame.y], [frame.right, level], [right, level],
    [tip, frame.bottom], [left, level], [frame.x, level],
  ] as Point[]).map((corner) => rotate(corner, angle, center));
  return [rectAround([0, 1, 2, 6].map((index) => corners[index])), corners];
}

/**
 * Where the line from the first point to the second one leaves the outline.
 *
 * Beyond the second point, draw.io only finds the outline of rectangles, ellipses, and the back of triangles.
 */
function lastCrossing(kind: Kind, corners: Point[], b: Rect, origin: Point, towards: Point): Point | null {
  const [dx, dy] = [towards[0] - origin[0], towards[1] - origin[1]];
  if (Math.abs(dx) + Math.abs(dy) < 1e-6) return null;
  const crossings: number[] = [];
  if (kind === "ellipse") {
    const [cx, cy] = b.center;
    const [ux, uy] = [((origin[0] - cx) * 2) / b.w, ((origin[1] - cy) * 2) / b.h];
    const [vx, vy] = [(dx * 2) / b.w, (dy * 2) / b.h];
    const [q, p, r] = [vx * vx + vy * vy, ux * vx + uy * vy, ux * ux + uy * uy - 1];
    if (p * p - q * r >= 0) crossings.push((-p + Math.sqrt(p * p - q * r)) / q);
  } else {
    for (const [index, a] of corners.entries()) {
      const e = corners[(index + 1) % corners.length];
      const [ex, ey, ax, ay] = [e[0] - a[0], e[1] - a[1], a[0] - origin[0], a[1] - origin[1]];
      const det = dx * ey - dy * ex;
      if (Math.abs(det) <= 1e-9) continue;
      const position = (ax * dy - ay * dx) / det;
      if (position < -1e-9 || position > 1 + 1e-9) continue;
      const crossing = (ax * ey - ay * ex) / det;
      const beyond = kind === "rect" || (kind === "triangle" && index === 2);
      if (crossing >= -1e-9 && (beyond || crossing <= 1 + 1e-9)) crossings.push(crossing);
    }
  }
  if (!crossings.length) return null;
  const t = Math.max(...crossings);
  return [origin[0] + t * dx, origin[1] + t * dy];
}

/**
 * Where a line that aims at the center of an outline ends, or null if it does not meet it.
 *
 * If upright, it stays horizontal or vertical if possible.
 */
function aim(kind: Kind, corners: Point[], bounds: Rect, towards: Point, upright: boolean): Point | null {
  const { center } = bounds;
  const [[x, y], [cx, cy]] = [towards, center];
  const [beside, level] = [x < bounds.x || x > bounds.right, bounds.y <= y && y <= bounds.bottom];
  const cross = (origin: Point) => lastCrossing(kind, corners, bounds, origin, towards);

  if (kind === "rect") {
    const hit = distance(center, towards) > 1e-6 ? cross(center) : ([bounds.right, cy] as Point);
    if (!upright || !hit) return hit;
    const [nearX, nearY] = clampInto(bounds, towards);
    return beside ? [nearX, nearY] : [x, level ? hit[1] : nearY];
  }
  if (kind === "ellipse") {
    // draw.io drops the fractions of the direction
    const [dx, dy] = [Math.trunc(x - cx), Math.trunc(y - cy)];
    if (!dx) return dy ? [cx, dy > 0 ? bounds.bottom : bounds.y] : towards;
    if (upright && level) {
      const half = (bounds.w / 2) * Math.sqrt(Math.max(0, 1 - (((y - cy) * 2) / bounds.h) ** 2));
      return [x <= bounds.x ? cx - half : cx + half, y];
    }
    if (upright && !beside) {
      const half = (bounds.h / 2) * Math.sqrt(Math.max(0, 1 - (((x - cx) * 2) / bounds.w) ** 2));
      return [x, y <= bounds.y ? cy - half : cy + half];
    }
    return lastCrossing(kind, corners, bounds, center, [cx + dx, cy + dy]);
  }
  if (kind === "rhombus") {
    if (Math.abs(x - cx) < 1e-6) return [cx, y < cy ? bounds.y : bounds.bottom];
    if (Math.abs(y - cy) < 1e-6) return [x < cx ? bounds.x : bounds.right, cy];
  }
  if (kind === "rhombus" || kind === "triangle") {
    let origin = center;
    if (upright && (!beside || level)) origin = beside || (kind === "triangle" && level) ? [cx, y] : [x, cy];
    return cross(origin) ?? (kind === "triangle" ? origin : null);
  }
  let origins: Point[] = [];
  if (upright && beside) {
    origins = [[cx, y], [x > cx ? bounds.x - 1 : bounds.right + 1, y]];
  } else if (upright) {
    origins = [[x, cy]];
    if (!level) origins.push([x, y > cy ? bounds.y - 1 : bounds.bottom + 1]);
  }
  for (const origin of [...origins, center]) {
    const point = cross(origin);
    if (point) return point;
  }
  return null;
}

function clampInto(b: Rect, [x, y]: Point): Point {
  return [Math.min(Math.max(x, b.x), b.right), Math.min(Math.max(y, b.y), b.bottom)];
}

/**
 * Where a line that comes from the point "towards" ends at a shape.
 *
 * The line aims at the center of the shape. If orthogonal, it stays horizontal or vertical as
 * long as it hits the shape that way.
 */
export function perimeterPoint(shape: Outline, towards: Point, orthogonal = false, spacing = 0): Point {
  if (shape.line.length) return middleOf(shape.line);
  const { style } = shape;
  const center = shape.area.center;
  const kind = outlineKind(shape);
  if (kind === "center" || shape.area.w <= 0 || shape.area.h <= 0) return center;
  const rotation = styleNumber(style, "rotation", 0);
  const mirror = ([x, y]: Point): Point => [
    style.flipH === "1" ? 2 * center[0] - x : x, style.flipV === "1" ? 2 * center[1] - y : y,
  ];
  const toPage = (point: Point): Point => rotate(mirror(point), rotation, center);

  towards = mirror(rotate(towards, -rotation, center));
  const bounds = shape.area.grow(spacing + styleNumber(style, "perimeterSpacing", 0));
  if (kind === "bar") {
    // Its thickness is that of the line in the middle
    let half = styleNumber(style, "strokeWidth", 1) / 2 - 1;
    if (style.backboneSize !== undefined) half += styleNumber(style, "backboneSize", 0) / 2 - 1;
    const [x, y] = clampInto(bounds, towards);
    const beside = (at: number, middle: number) => middle + (at >= middle ? half : -half - 1);
    const isUpright = style.direction === "north" || style.direction === "south";
    return toPage(isUpright ? [beside(towards[0], center[0]), y] : [x, beside(towards[1], center[1])]);
  }
  if (kind === "lifeline") {
    const head = Math.min(Math.max(shapeSize("umllifeline", style, "size"), 0), bounds.h);
    return toPage([center[0], Math.min(Math.max(towards[1], bounds.y + head), bounds.bottom)]);
  }
  const upright = kind === "orthogonal" || (orthogonal && modulo(rotation, 90) === 0);
  if (kind === "callout") {
    const [body, corners] = calloutOf(style, bounds);
    // Lines that do not slant also reach the tail
    const tail = upright ? aim(kind, corners, bounds, towards, true) : null;
    if (tail && Math.min(Math.abs(tail[0] - towards[0]), Math.abs(tail[1] - towards[1])) < 0.01) return toPage(tail);
    return toPage(aim("rect", cornersOf("rect", style, body), body, towards, upright) ?? body.center);
  }
  const outline = kind === "orthogonal" ? "rect" : kind;
  return toPage(aim(outline, cornersOf(outline, style, bounds), bounds, towards, upright) ?? center);
}

/**
 * The fixed connection point of a shape (exitX, exitY, ...): fractions of its size plus an offset (px).
 *
 * Unless onOutline is off (exitPerimeter=0), the point is moved to the outline. draw.io does not
 * mirror it then, not even for shapes that are, unless they have legacyAnchorPoints=0.
 */
export function anchorPoint(
  shape: Outline, relX: number, relY: number, dx: number, dy: number, onOutline: boolean,
): Point {
  const { style } = shape;
  let bounds = shape.area;
  const center = bounds.center;
  const { direction } = style;
  const flips = !onOutline || style.legacyAnchorPoints === "0";
  let [flipX, flipY] = [flips && style.flipH === "1", flips && style.flipV === "1"];
  if (direction === "north" || direction === "south") {
    bounds = new Rect(center[0] - bounds.h / 2, center[1] - bounds.w / 2, bounds.h, bounds.w);
    [flipX, flipY] = [flipY, flipX];
  }
  const [x, y] = [bounds.x + relX * bounds.w + dx, bounds.y + relY * bounds.h + dy];
  let point: Point = [flipX ? 2 * center[0] - x : x, flipY ? 2 * center[1] - y : y];
  if (style.anchorPointDirection !== "0") {
    point = rotate(point, lookup(ANGLES, direction ?? "") ?? 0, center);
  }
  point = rotate(point, styleNumber(style, "rotation", 0), center);
  return onOutline ? perimeterPoint(shape, point) : point;
}
