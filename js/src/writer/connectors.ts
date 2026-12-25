/** Adds lines and connectors to slides. */
import { mapArrow, mapDashPattern } from "../data/lines";
import { distance, type Point } from "../geom/polyline";
import { pxToEmu } from "../geom/units";
import type { Arrow, ConnectorElement, Style } from "../model/model";
import { elbowGeometry } from "./connector_shape";
import { presetNode, type Frame, type Slide } from "./slide";
import { emptyText } from "./text";
import { geometryNode } from "./vector_shape";
import { el, lineNode, shadowNode, type XmlNode } from "./xml";

/** Bends smaller than this (px) are left out. */
const STRAIGHT_TOLERANCE = 0.5;

/** Lines at least this thick (px) get large arrowheads if the style has no size. */
const THICK_LINE = 2.5;
const LARGE_ARROW = 12;

/** Size (px) of arrowheads in draw.io if the style has none. */
const DEFAULT_ARROW_SIZE = 6;

function straightFrame(start: Point, end: Point): Frame {
  const [x1, y1, x2, y2] = [...start, ...end].map(pxToEmu);
  return {
    x: Math.min(x1, x2), y: Math.min(y1, y2), w: Math.abs(x2 - x1), h: Math.abs(y2 - y1), flipH: x2 < x1, flipV: y2 < y1,
  };
}

/** The line and shadow of a connector. */
function paint(style: Style, start: Arrow | null = null, end: Arrow | null = null): (XmlNode | null)[] {
  // The names are those of OOXML: the head is where the line starts
  const ends = ([["a:headEnd", start], ["a:tailEnd", end]] as const).flatMap(([tag, arrow]) => {
    if (!arrow) return [];
    const look = mapArrow(arrow.type, arrow.size ?? (style.stroke_width >= THICK_LINE ? LARGE_ARROW : null));
    return look ? [el(tag, { type: look[0], w: look[1], len: look[2] })] : [];
  });
  const line = lineNode(style.stroke, style.stroke_width, style.stroke_opacity, mapDashPattern(style.dash), ends);
  return [line, shadowNode(style.has_shadow)];
}

/** Add a straight line without arrowheads. */
export function addLine(slide: Slide, name: string | null, start: Point, end: Point, style: Style): void {
  slide.addConnector(name, straightFrame(start, end), [presetNode("line"), ...paint(style)]);
}

function isHollowOval(arrow: Arrow | null): arrow is Arrow {
  return arrow !== null && arrow.type.toLowerCase() === "oval" && !arrow.filled;
}

/**
 * Add a native connector, or a freeform if PowerPoint has none with this path.
 *
 * Returns the element for the shapes that it is attached to, or null for a freeform.
 */
export function addConnector(slide: Slide, connector: ConnectorElement): XmlNode | null {
  const { style, curved, start_arrow: start, end_arrow: end } = connector;
  const points = simplify(connector.points);
  const gap = (arrow: Arrow | null) =>
    isHollowOval(arrow) ? ovalDiameter(arrow, style) / 2 - style.stroke_width / 2 : 0;
  const path = trim(trim(points, gap(start)).reverse(), gap(end)).reverse();

  const name = connector.id ? `drawio2pptx:connector:${connector.id}` : null;
  const look = paint(style, isHollowOval(start) ? null : start, isHollowOval(end) ? null : end);
  const elbow = elbowGeometry(path, curved);
  let ends: XmlNode | null = null;
  if (points.length === 2) {
    ends = slide.addConnector(name, straightFrame(path[0], path[path.length - 1]), [presetNode("line"), ...look]);
  } else if (elbow) {
    ends = slide.addConnector(name, elbow.frame, [presetNode(elbow.preset, elbow.guides), ...look]);
  } else {
    addFreeform(slide, name, path, curved, look);
  }

  // PowerPoint has no hollow ovals at the end of lines, so draw them as shapes
  for (const [side, arrow, center] of [
    ["start", start, points[0]], ["end", end, points[points.length - 1]],
  ] as [string, Arrow | null, Point][]) {
    if (isHollowOval(arrow)) {
      addOval(slide, `drawio2pptx:marker:open-oval:${connector.id}:${side}`, center, ovalDiameter(arrow, style), style);
    }
  }
  return ends;
}

function ovalDiameter(arrow: Arrow, style: Style): number {
  return Math.max(arrow.size ?? DEFAULT_ARROW_SIZE, 1, 6 + style.stroke_width * 1.25);
}

function addOval(slide: Slide, name: string, [x, y]: Point, diameter: number, style: Style): void {
  const size = pxToEmu(diameter);
  const frame = { x: pxToEmu(x - diameter / 2), y: pxToEmu(y - diameter / 2), w: size, h: size };
  slide.addShape(name, frame, "ellipse", [
    presetNode("ellipse"), el("a:noFill"), lineNode(style.stroke, style.stroke_width, style.stroke_opacity),
    shadowNode(false),
  ], emptyText());
}

/** Add an open path through the points. A curve passes the middle of each segment, as in draw.io. */
function addFreeform(
  slide: Slide, name: string | null, points: Point[], curved: boolean, look: (XmlNode | null)[],
): void {
  const emu = points.map((point): Point => [pxToEmu(point[0]), pxToEmu(point[1])]);
  const [xs, ys] = [emu.map(([x]) => x), emu.map(([, y]) => y)];
  const [x, y] = [Math.min(...xs), Math.min(...ys)];
  const [w, h] = [Math.max(...xs) - x, Math.max(...ys) - y];
  const corners = emu.map(([left, top]): Point => [left - x, top - y]);
  const command = (tag: string, ...items: Point[]) => el(tag, {}, ...items.map(([px, py]) => el("a:pt", { x: px, y: py })));

  const path = [command("a:moveTo", corners[0])];
  if (!curved || corners.length < 3) {
    path.push(...corners.slice(1).map((corner) => command("a:lnTo", corner)));
  } else {
    for (let index = 1; index < corners.length - 1; index++) {
      const [control, end] = [corners[index], corners[index + 1]];
      const middle: Point = [Math.floor((control[0] + end[0]) / 2), Math.floor((control[1] + end[1]) / 2)];
      path.push(command("a:quadBezTo", control, index < corners.length - 2 ? middle : end));
    }
  }
  slide.addShape(name, { x, y, w, h }, null, [geometryNode(path, w, h, false), el("a:noFill"), ...look], emptyText());
}

/** The distance of a point from a segment or, if it is not clamped, from the whole line. */
function distanceToSegment(point: Point, start: Point, end: Point, clamp: boolean): number {
  const [dx, dy] = [end[0] - start[0], end[1] - start[1]];
  const lengthSquared = dx * dx + dy * dy;
  if (lengthSquared <= 1e-9) return clamp ? distance(point, start) : 0;
  let t = ((point[0] - start[0]) * dx + (point[1] - start[1]) * dy) / lengthSquared;
  if (clamp) t = Math.min(Math.max(t, 0), 1);
  return distance(point, [start[0] + t * dx, start[1] + t * dy]);
}

/** Leave out points that lie on a straight line. Only the two ends remain if the whole path is straight. */
function simplify(points: Point[]): Point[] {
  const [first, last] = [points[0], points[points.length - 1]];
  const bends: Point[] = [];
  for (let index = 1; index < points.length - 1; index++) {
    const previous = bends[bends.length - 1] ?? first;
    if (distanceToSegment(points[index], previous, points[index + 1], true) > STRAIGHT_TOLERANCE) {
      bends.push(points[index]);
    }
  }
  const isBent = bends.some((point) => distanceToSegment(point, first, last, false) > STRAIGHT_TOLERANCE);
  return isBent ? [first, ...bends, last] : [first, last];
}

/** Shorten a path at its start. */
function trim(points: Point[], by: number): Point[] {
  const result = [...points];
  while (by > 1e-6) {
    const [[x1, y1], [x2, y2]] = result;
    const length = distance(result[0], result[1]);
    if (result.length > 2 && length <= by) {
      by -= length;
      result.shift();
      continue;
    }
    if (length > 1e-6) {
      const t = Math.min(by / length, 0.9);
      result[0] = [x1 + (x2 - x1) * t, y1 + (y2 - y1) * t];
    }
    break;
  }
  return result;
}
