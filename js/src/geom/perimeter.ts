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
  const xs = points.map(([x]) => x);
  const ys = points.map(([, y]) => y);
  const [left, top] = [Math.min(...xs), Math.min(...ys)];
  const area = new Rect(left, top, Math.max(...xs) - left, Math.max(...ys) - top);
  return { area, shapeType: "rectangle", style: {}, line: points };
}

/** Rotate a point clockwise (y points down) around a center. */
export function rotate(point: Point, degrees: number, center: Point): Point {
  if (modulo(degrees, 360) === 0) return point;
  const angle = (degrees * Math.PI) / 180;
  const [cos, sin] = [Math.cos(angle), Math.sin(angle)];
  const [dx, dy] = [point[0] - center[0], point[1] - center[1]];
  return [center[0] + dx * cos - dy * sin, center[1] + dx * sin + dy * cos];
}

type Kind =
  | "rect" | "ellipse" | "rhombus" | "triangle" | "parallelogram" | "trapezoid" | "hexagon" | "step" | "callout"
  | "center" // lines run to the center
  | "bar" // lines run to the nearest point, as for the bars of a sequence diagram
  | "lifeline"; // lines run to the line below its head

const KINDS: Kind[] = [
  "ellipse", "rhombus", "triangle", "parallelogram", "trapezoid", "hexagon", "step", "callout", "lifeline",
];

function outlineKind(shape: Outline): Kind {
  const name = shape.style.perimeter;
  if (name) {
    const kind = name.replaceAll("Perimeter2", "").replaceAll("Perimeter", "");
    if (kind === "none" || kind === "center") return "center";
    if (kind === "orthogonal" || kind === "backbone") return "bar";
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
  const turn = lookup({ north: 270, south: 90, west: 180 }, style.direction ?? "");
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
  if (kind === "callout") {
    b = new Rect(b.x, b.y, b.w, b.h - Math.max(0, Math.min(b.h, shapeSize("callout", style, "size"))));
  }
  return [[b.x, b.y], [b.right, b.y], [b.right, b.bottom], [b.x, b.bottom]];
}

/** Where the line through two points leaves the outline, in the direction of the second one. */
function lastCrossing(
  kind: Kind, style: StyleValues, b: Rect, origin: Point, towards: Point,
): Point | null {
  const [dx, dy] = [towards[0] - origin[0], towards[1] - origin[1]];
  const crossings: number[] = [];
  if (kind === "ellipse") {
    const [cx, cy] = b.center;
    const [ux, uy] = [((origin[0] - cx) * 2) / b.w, ((origin[1] - cy) * 2) / b.h];
    const [vx, vy] = [(dx * 2) / b.w, (dy * 2) / b.h];
    const [q, p, r] = [vx * vx + vy * vy, ux * vx + uy * vy, ux * ux + uy * uy - 1];
    if (p * p - q * r >= 0) crossings.push((-p + Math.sqrt(p * p - q * r)) / q);
  } else {
    const corners = cornersOf(kind, style, b);
    for (const [index, a] of corners.entries()) {
      const e = corners[(index + 1) % corners.length];
      const [ex, ey, ax, ay] = [e[0] - a[0], e[1] - a[1], a[0] - origin[0], a[1] - origin[1]];
      const det = dx * ey - dy * ex;
      if (Math.abs(det) <= 1e-9) continue;
      const position = (ax * dy - ay * dx) / det;
      if (position >= -1e-9 && position <= 1 + 1e-9) crossings.push((ax * ey - ay * ex) / det);
    }
  }
  if (!crossings.length) return null;
  const t = Math.max(...crossings);
  return [origin[0] + t * dx, origin[1] + t * dy];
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
  if (kind === "bar") return toPage(clampInto(bounds, towards));
  if (kind === "lifeline") {
    const head = Math.min(Math.max(shapeSize("umllifeline", style, "size"), 0), bounds.h);
    return toPage([center[0], Math.min(Math.max(towards[1], bounds.y + head), bounds.bottom)]);
  }
  let origin = center;
  if (orthogonal && modulo(rotation, 90) === 0) {
    if (bounds.x <= towards[0] && towards[0] <= bounds.right) origin = [towards[0], center[1]];
    else if (bounds.y <= towards[1] && towards[1] <= bounds.bottom) origin = [center[0], towards[1]];
    else if (kind === "rect") return toPage(clampInto(bounds, towards));
  }
  if (distance(origin, towards) < 1e-6) {
    towards = origin[0] === center[0] ? [origin[0] + 1, origin[1]] : [origin[0], origin[1] + 1];
  }
  return toPage(lastCrossing(kind, style, bounds, origin, towards) ?? center);
}

/**
 * The fixed connection point of a shape (exitX, exitY, ...): fractions of its size plus an offset (px).
 *
 * Unless onOutline is off (exitPerimeter=0), the point is moved to the outline.
 */
export function anchorPoint(
  shape: Outline, relX: number, relY: number, dx: number, dy: number, onOutline: boolean,
): Point {
  const { style } = shape;
  let bounds = shape.area;
  const center = bounds.center;
  const { direction } = style;
  let [flipX, flipY] = [style.flipH === "1", style.flipV === "1"];
  if (direction === "north" || direction === "south") {
    bounds = new Rect(center[0] - bounds.h / 2, center[1] - bounds.w / 2, bounds.h, bounds.w);
    [flipX, flipY] = [flipY, flipX];
  }
  const [x, y] = [bounds.x + relX * bounds.w + dx, bounds.y + relY * bounds.h + dy];
  let point: Point = [flipX ? 2 * center[0] - x : x, flipY ? 2 * center[1] - y : y];
  if (style.anchorPointDirection !== "0") {
    const turn = direction === "north" ? 270 : direction === "west" ? 180 : direction === "south" ? 90 : 0;
    point = rotate(point, turn, center);
  }
  point = rotate(point, styleNumber(style, "rotation", 0), center);
  return onOutline ? perimeterPoint(shape, point) : point;
}
