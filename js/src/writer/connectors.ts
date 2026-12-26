/** Adds lines and connectors to slides. */
import { isNativeArrow, mapArrow } from "../data/lines";
import { cutStart, distance, pathSegments, type Point } from "../geom/polyline";
import { pxToEmu } from "../geom/units";
import type { Arrow, ConnectorElement, Style } from "../model/model";
import { elbowGeometry } from "./connector_shape";
import { addMarker, findMarker, type Marker } from "./markers";
import { presetNode, type Frame, type Slide } from "./slide";
import { emptyText } from "./text";
import { geometryNode } from "./vector_shape";
import { el, lineNode, shadowNode, type XmlNode } from "./xml";

/** Bends smaller than this (px) are left out. */
const STRAIGHT_TOLERANCE = 0.5;

/** Lines at least this thick (px) get large arrowheads if the style has no size. */
const THICK_LINE = 2.5;
const LARGE_ARROW = 12;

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
    if (!arrow || !isNativeArrow(arrow)) return [];
    const look = mapArrow(arrow.type, arrow.size ?? (style.stroke_width >= THICK_LINE ? LARGE_ARROW : null));
    return look ? [el(tag, { type: look[0], w: look[1], len: look[2] })] : [];
  });
  const line = lineNode(style, ends);
  return [line, shadowNode(style.shadow)];
}

/** Add a straight line without arrowheads. */
export function addLine(slide: Slide, name: string | null, start: Point, end: Point, style: Style): void {
  slide.addConnector(name, straightFrame(start, end), [presetNode("line"), ...paint(style)]);
}

/**
 * Add a native connector, or a freeform if PowerPoint has none with this path.
 *
 * Returns the element for the shapes that it is attached to, or null for a freeform.
 */
export function addConnector(slide: Slide, connector: ConnectorElement): XmlNode | null {
  const { style, curved, start_arrow: start, end_arrow: end } = connector;
  const points = connector.bezier ? connector.points : simplify(connector.points);
  const last = points.length - 1;
  const startMarker = start && !isNativeArrow(start) ? findMarker(start, style.stroke_width, true) : null;
  const endMarker = end && !isNativeArrow(end) ? findMarker(end, style.stroke_width, false) : null;
  const path = cutStart(cutStart(points, startMarker?.cut ?? 0).reverse(), endMarker?.cut ?? 0).reverse();

  const name = connector.id ? `drawio2pptx:connector:${connector.id}` : null;
  const look = paint(style, start, end);
  const elbow = connector.bezier ? null : elbowGeometry(path, curved);
  let ends: XmlNode | null = null;
  if (points.length === 2) {
    ends = slide.addConnector(name, straightFrame(path[0], path[path.length - 1]), [presetNode("line"), ...look]);
  } else if (elbow) {
    ends = slide.addConnector(name, elbow.frame, [presetNode(elbow.preset, elbow.guides), ...look]);
  } else {
    addFreeform(slide, name, path, connector, look);
  }

  for (const [side, arrow, marker, tip, before] of [
    ["start", start, startMarker, points[0], points[1]], ["end", end, endMarker, points[last], points[last - 1]],
  ] as [string, Arrow | null, Marker | null, Point, Point][]) {
    const length = distance(tip, before);
    if (arrow && marker && length > 0) {
      const direction: Point = [(tip[0] - before[0]) / length, (tip[1] - before[1]) / length];
      addMarker(slide, `drawio2pptx:marker:${connector.id}:${side}`, arrow, marker, tip, direction, style);
    }
  }
  return ends;
}

/** Add an open path through the points. */
function addFreeform(
  slide: Slide, name: string | null, points: Point[], connector: ConnectorElement, look: (XmlNode | null)[],
): void {
  const emu = points.map((point): Point => [pxToEmu(point[0]), pxToEmu(point[1])]);
  const [xs, ys] = [emu.map(([x]) => x), emu.map(([, y]) => y)];
  const [x, y] = [Math.min(...xs), Math.min(...ys)];
  const [w, h] = [Math.max(...xs) - x, Math.max(...ys) - y];
  const corners = emu.map(([left, top]): Point => [left - x, top - y]);
  const command = (tag: string, ...items: Point[]) => el(tag, {}, ...items.map(([px, py]) => el("a:pt", { x: px, y: py })));

  const { curved, bezier, corner_radius: radius } = connector;
  const segments = pathSegments(corners, curved, bezier, pxToEmu(radius));
  const path = [
    command("a:moveTo", corners[0]),
    ...segments.map((segment) => command(
      ["a:lnTo", "a:quadBezTo", "a:cubicBezTo"][segment.length - 1],
      ...segment.map(([px, py]): Point => [Math.floor(px), Math.floor(py)]),
    )),
  ];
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
