/** Connectors that draw.io draws wider than a line: links, block arrows, tapered lines, pipes and wires. */
import { DEFAULT_ARROW_SIZE } from "../data/lines";
import { lookup } from "../data/lookup";
import { styleNumber, type StyleValues } from "../data/shapes";
import { findMarker, mapPoints, placeMarker } from "../geom/arrowheads";
import { cutStart, distance, flattenPath, type Point } from "../geom/polyline";
import {
  Arrow, ConnectorElement, create, SHAPE_FILL, SHAPE_STROKE, ShapeElement, Style, VectorPart, type Command,
} from "../model/model";

/** Of the plain arrow: width of the line, and width and length of the head. */
const ARROW_WIDTH = 10;
const ARROW_HEAD = 30;

/** Drawn as a shape instead of a line. */
const SHAPES = [
  "link", "flexarrow", "arrow", "taperedarrow", "mxgraph.networks.comm_link_edge",
  "mxgraph.arrows2.wedgearrow", "mxgraph.arrows2.wedgearrowdashed", "mxgraph.arrows2.wedgearrowdashed2",
];
const NOT_FILLED = ["link", "mxgraph.arrows2.wedgearrowdashed", "mxgraph.arrows2.wedgearrowdashed2"];
/** How far the tips of arrowheads are from the end of a line, in line widths. */
const TIPS: Record<string, number> = {
  classic: 1.118, classicthin: 1.118, block: 1.118, blockthin: 1.118, doubleblock: 1.118, async: 1.118,
  open: 1.118, openthin: 1.118, diamond: 0.7071, diamondthin: 0.9862,
};
/**
 * Arrowheads that a tapered line is one shape with, unless they are hollow or have a color of their own. Some grow
 * with the width of the line, which are this many times longer than half as wide.
 */
const MERGED = ["classic", "classicthin", "block", "blockthin", "diamond", "diamondthin", "doubleblock", "box"];
const LENGTHS: Record<string, number> = { classic: 2, block: 2, classicthin: 3, blockthin: 3 };
/** Of a dashed wedge. */
const MOST_STEPS = 1000;

/** An arrowhead of a band. */
interface Head {
  length: number;
  halfWidth: number;
  /** How deep its back is cut in. */
  notch: number;
}

type HalfWidth = (part: number) => number;

function towards(start: Point, end: Point, by: number): Point {
  const part = by / (distance(start, end) || 1);
  return [start[0] + (end[0] - start[0]) * part, start[1] + (end[1] - start[1]) * part];
}

function normal(start: Point, end: Point): Point {
  const length = distance(start, end) || 1;
  return [(start[1] - end[1]) / length, (end[0] - start[0]) / length];
}

/** The two sides of a band along a path. The width depends on the part of the length that is behind (0 to 1). */
function offset(path: Point[], halfWidth: HalfWidth): [left: Point[], right: Point[]] {
  const points = path.filter((point, index) => index === 0 || distance(point, path[index - 1]) > 1e-6);
  const normals = points.slice(1).map((end, index) => normal(points[index], end));
  if (!normals.length) normals.push([0, 1]);
  const lengths = [0];
  for (let index = 1; index < points.length; index++) {
    lengths.push(lengths[index - 1] + distance(points[index - 1], points[index]));
  }
  const [left, right]: [Point[], Point[]] = [[], []];
  for (const [index, [x, y]] of points.entries()) {
    const [before, after] = [normals[Math.max(index - 1, 0)], normals[Math.min(index, normals.length - 1)]];
    let [dx, dy] = [before[0] + after[0], before[1] + after[1]];
    let size = Math.hypot(dx, dy);
    if (size < 1e-6) [dx, dy, size] = [after[0], after[1], 1]; // the path turns back
    // Longer at corners, but not without limit
    const reach = halfWidth(lengths[index] / (lengths[lengths.length - 1] || 1)) / Math.max(0.5, size / 2) / size;
    left.push([x + dx * reach, y + dy * reach]);
    right.push([x - dx * reach, y - dy * reach]);
  }
  return [left, right];
}

function drawHead(tip: Point, base: Point, halfWidth: number): Point[] {
  const [nx, ny] = normal(base, tip);
  return [
    [base[0] + nx * halfWidth, base[1] + ny * halfWidth], tip, [base[0] - nx * halfWidth, base[1] - ny * halfWidth],
  ];
}

function toCommands(points: Point[], close: boolean): Command[] {
  const path = points.map((point, index): Command => [index ? "L" : "M", ...point]);
  return close ? [...path, ["Z"]] : path;
}

/** A band with arrowheads at its start and end. */
function drawBand(points: Point[], halfWidth: HalfWidth, [startHead, endHead]: [Head | null, Head | null]): Command[] {
  const [startTip, endTip] = [points[0], points[points.length - 1]];
  if (startHead) points = cutStart(points, startHead.length);
  if (endHead) points = cutStart([...points].reverse(), endHead.length).reverse();
  const [startBase, endBase] = [points[0], points[points.length - 1]];
  if (startHead) points = [towards(startBase, startTip, startHead.notch), ...points];
  if (endHead) points = [...points, towards(endBase, endTip, endHead.notch)];
  const [left, right] = offset(points, halfWidth);
  return toCommands([
    ...left, ...(endHead ? drawHead(endTip, endBase, endHead.halfWidth) : []),
    ...right.reverse(), ...(startHead ? drawHead(startTip, startBase, startHead.halfWidth) : []),
  ], true);
}

/** A lightning flash between two points. */
function drawFlash(start: Point, end: Point): Command[] {
  const [dx, dy] = [end[0] - start[0], end[1] - start[1]];
  // How far its corners are along and beside the line, as parts of its length
  const corners = [[0.05, 0], [0.59, -0.09], [0.53, 0.03], [0.95, 0], [0.41, 0.09], [0.47, -0.03]];
  return toCommands(corners.map(([along, beside]): Point =>
    [start[0] + dx * along - dy * beside, start[1] + dy * along + dx * beside]), true);
}

/** A wedge that ends in a point, or the lines across it if there are steps. */
function drawWedge(start: Point, end: Point, halfWidth: number, steps: number): Command[] {
  const [nx, ny] = normal(start, end);
  if (!steps) {
    const sides = [-halfWidth, halfWidth].map((by): Point => [start[0] + nx * by, start[1] + ny * by]);
    return toCommands([...sides, end], true);
  }
  return Array.from({ length: steps + 1 }, (_, step) => {
    const [x, y] = towards(start, end, (distance(start, end) * step) / steps);
    // draw.io draws a short line at the end, too
    const half = halfWidth * (1 - (step < steps ? step : 0.98 * step) / steps);
    return toCommands([[x - nx * half, y - ny * half], [x + nx * half, y + ny * half]], false);
  }).flat();
}

function drawOutline(connector: ConnectorElement, shape: string, values: StyleValues): Command[] {
  const line = Math.max(connector.style.stroke_width, 0);
  const number = (key: string, fallback: number) => styleNumber(values, key, fallback);
  const heads = (measure: (size: number, arrow: Arrow, name: string) => Head): [Head | null, Head | null] => [
    connector.start_arrow && measure(connector.start_arrow.size ?? 6, connector.start_arrow, "startWidth"),
    connector.end_arrow && measure(connector.end_arrow.size ?? 6, connector.end_arrow, "endWidth"),
  ];
  const ends: [Point, Point] = [connector.points[0], connector.points[connector.points.length - 1]];
  if (shape.endsWith("comm_link_edge")) return drawFlash(...ends);
  if (shape.includes("wedgearrow")) {
    let steps = shape.endsWith("dashed") ? 8 : 0;
    if (shape.endsWith("dashed2")) {
      const size = number("stepSize", 10);
      steps = size > 0 ? Math.min(Math.trunc(distance(...ends) / size), MOST_STEPS) : 0;
      if (!steps) return toCommands([ends[0], ends[0]], false);
    }
    return drawWedge(...ends, Math.max(number("startWidth", 20), 0), steps);
  }
  if (shape === "arrow") {
    return drawBand(ends, () => ARROW_WIDTH / 2, [null, { length: ARROW_HEAD, halfWidth: ARROW_HEAD / 2, notch: 0 }]);
  }
  const half = (number("width", shape === "link" ? 4 : 10) + Math.max(line - 1, 0)) / 2;
  const { curved, bezier, corner_radius } = connector;
  const points = flattenPath(connector.points, curved, bezier, corner_radius ? half : 0);
  if (shape === "link") return offset(points, () => half).flatMap((side) => toCommands(side, false));
  return drawBand(points, () => half, heads((size, _, name) =>
    ({ length: 3 * size, halfWidth: half + number(name, 20) / 2, notch: 0 })));
}

/** A line that gets thinner, and those of its arrowheads that are shapes of their own. */
function drawTapered(connector: ConnectorElement, values: StyleValues): VectorPart[] {
  const { curved, bezier, corner_radius, style } = connector;
  const { stroke_width } = style;
  const line = Math.max(stroke_width, 0);
  const widths = [["startWidth", 12], ["endWidth", 2]] as const;
  const [start, end] = widths.map(([key, fallback]) => Math.max(styleNumber(values, key, fallback), 0));
  let points = [...connector.points];
  const heads: [Head | null, Head | null] = [null, null];
  const merged: Command[] = [];
  const parts: VectorPart[] = [];
  for (const [index, arrow] of [connector.start_arrow, connector.end_arrow].entries()) {
    const length = distance(points[0], points[1]);
    if (arrow && length > 0) {
      const name = index ? "end" : "start";
      const width = index ? end : start;
      const size = arrow.size ?? DEFAULT_ARROW_SIZE;
      const [kind, ownColor] = [arrow.type.toLowerCase(), values[`${name}FillColor`]];
      const isMerged = MERGED.includes(kind) && values[`${name}Fill`] !== "0" && !ownColor;
      const ratio = lookup(LENGTHS, kind);
      if (isMerged && ratio) {
        const head = size + (width * ratio) / 2 + line;
        heads[index] = { length: head, halfWidth: head / ratio, notch: kind.startsWith("classic") ? head / 4 : 0 };
        points = cutStart(points, TIPS[kind] * line);
      } else {
        const marker = findMarker(create(Arrow, { ...arrow, size: size + width }), line, !index);
        const direction: Point = [(points[0][0] - points[1][0]) / length, (points[0][1] - points[1][1]) / length];
        for (const [commands, color] of marker ? placeMarker(marker, points[0], direction) : []) {
          if (isMerged) {
            merged.push(...commands);
            continue;
          }
          const fill = color === SHAPE_FILL && ownColor ? arrow.fill ?? SHAPE_STROKE : color;
          parts.push(create(VectorPart, {
            commands, fill, stroke: SHAPE_STROKE, stroke_width, pattern: fill ? arrow.pattern : null,
          }));
        }
        points = cutStart(points, marker?.cut ?? 0);
      }
    }
    points = [...points].reverse(); // The first point is now the end, and the start again after the second turn
  }
  const band = drawBand(
    flattenPath(points, curved, bezier, corner_radius), (part) => (start + (end - start) * part) / 2, heads,
  );
  return [create(VectorPart, {
    commands: [...band, ...merged], fill: SHAPE_FILL, stroke: SHAPE_STROKE, stroke_width, dashed: Boolean(style.dash),
  }), ...parts];
}

/** Give two lines on top of each other the same arrowheads, of which the one in front has a thinner line. */
function outlineArrows(back: ConnectorElement, front: ConnectorElement): void {
  const thinner = back.style.stroke_width - front.style.stroke_width;
  const { stroke } = front.style;
  let points = [...back.points];
  for (const name of ["start_arrow", "end_arrow"] as const) {
    const arrow = back[name];
    if (arrow) {
      // With their own colors, they are drawn as shapes. Their tips are further back the wider the line is
      const isOval = arrow.type.toLowerCase() === "oval"; // It does not grow with the line
      const size = (arrow.size ?? DEFAULT_ARROW_SIZE) + (isOval ? 0 : thinner);
      front[name] = create(Arrow, { ...arrow, size, fill: stroke, stroke });
      back[name] = create(Arrow, { ...arrow, fill: back.style.stroke, stroke: back.style.stroke });
      points = cutStart(points, (lookup(TIPS, arrow.type.toLowerCase()) ?? 0) * thinner);
    }
    points.reverse(); // The first point is now the end, and the start again after the second turn
  }
  front.points = points;
}

/**
 * Return what is drawn for a connector: itself, a shape instead of it, or two lines on top of each other.
 *
 * Nothing is drawn if it has no length.
 *
 * The fill of its style is the one of the wide part.
 */
export function widen(connector: ConnectorElement, name: string, values: StyleValues): (ConnectorElement | ShapeElement)[] {
  const { style, id, link } = connector;
  const shape = name.toLowerCase();
  if (connector.points.every((point) => distance(connector.points[0], point) < 1)) return [];
  if (SHAPES.includes(shape)) {
    const parts = shape === "taperedarrow" ? drawTapered(connector, values) : [create(VectorPart, {
      commands: drawOutline(connector, shape, values),
      fill: NOT_FILLED.includes(shape) ? null : SHAPE_FILL, stroke: SHAPE_STROKE,
      stroke_width: style.stroke_width, dashed: Boolean(style.dash),
    })];
    const [xs, ys]: [number[], number[]] = [[], []];
    for (const { commands } of parts) {
      mapPoints(commands, (point) => {
        xs.push(point[0]);
        ys.push(point[1]);
        return point;
      });
    }
    const [x, y] = [Math.min(...xs), Math.min(...ys)];
    for (const part of parts) part.commands = mapPoints(part.commands, (point) => [point[0] - x, point[1] - y]);
    return [create(ShapeElement, {
      id, link, x, y, w: Math.max(Math.max(...xs) - x, 1), h: Math.max(Math.max(...ys) - y, 1), parts, style,
    })];
  }
  const { fill, stroke_width: width } = style;
  Object.assign(style, { fill: null, gradient_color: null, fill_pattern: null });
  let [outer, inner] = [width, 0];
  if (shape === "fillededge") inner = width >= 3 ? width - 2 : 0;
  else if (shape === "pipe") {
    inner = Math.max(styleNumber(values, "width", 4), 0);
    outer = inner + 2 * width;
  } else if (shape === "wire") inner = width;
  if (!inner) return [connector];
  const top = create(Style, { ...style, stroke: fill, stroke_width: inner, stroke_opacity: style.fill_opacity, shadow: null });
  connector.style = create(Style, {
    ...style, stroke_width: outer, ...(shape === "fillededge" ? {} : { dash: null, dash_pattern: [] }),
  });
  if (fill === null) return [connector];
  const front = create(ConnectorElement, {
    ...connector, id: null, link: null, start_arrow: null, end_arrow: null, style: top,
  });
  if (shape === "fillededge") {
    top.stroke_opacity = style.stroke_opacity;
    front.id = `${id}-fill`;
    outlineArrows(connector, front);
  }
  return [connector, front];
}
