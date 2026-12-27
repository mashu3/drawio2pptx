/** Adds lines and connectors to slides. */
import { isNativeArrow, mapArrow } from "../data/lines";
import { cutStart, distance, distanceToSegment, pathSegments, type Point } from "../geom/polyline";
import { pxToEmu } from "../geom/units";
import type { Arrow, ConnectorElement, LineJumps, Style } from "../model/model";
import { elbowGeometry } from "./connector_shape";
import { jumpPaths } from "./line_jumps";
import { addMarker, findMarker, type Marker } from "./markers";
import { presetNode, type Frame, type Slide } from "./slide";
import { sketchLine } from "./sketch";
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
  const frame = straightFrame(start, end);
  slide.addConnector(name, frame, sketchLine([presetNode("line"), ...paint(style)], frame, style, true));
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
  // Elbow connectors have sharp corners, so they are only for lines that can follow a shape
  const isRounded = connector.corner_radius > 0 && !curved;
  const isLoose = !connector.source_id && !connector.target_id;
  const elbow = connector.bezier || (isRounded && isLoose) ? null : elbowGeometry(path, curved);
  let ends: XmlNode | null = null;
  if (connector.jumps) {
    addJumpingLine(slide, name, path, connector, connector.jumps);
  } else if (points.length === 2) {
    const frame = straightFrame(path[0], path[path.length - 1]);
    ends = slide.addConnector(name, frame, sketchLine([presetNode("line"), ...look], frame, style, true));
  } else if (elbow) {
    const properties = [presetNode(elbow.preset, elbow.guides), ...look];
    ends = slide.addConnector(name, elbow.frame, sketchLine(properties, elbow.frame, style, true));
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

/** Add a freeform with open paths. Each has its start, and its lines and curves. Their positions are in EMU. */
function addPaths(
  slide: Slide, name: string | null, paths: Point[][][], style: Style, look: (XmlNode | null)[],
): void {
  const points = paths.flat(2);
  const [xs, ys] = [points.map(([x]) => x), points.map(([, y]) => y)];
  const [x, y] = [Math.min(...xs), Math.min(...ys)];
  const [w, h] = [Math.max(...xs) - x, Math.max(...ys) - y];
  const command = (tag: string, items: Point[]) => el(
    tag, {}, ...items.map(([px, py]) => el("a:pt", { x: Math.floor(px - x), y: Math.floor(py - y) })),
  );
  const nodes = paths.flatMap(([start, ...segments]) => [
    command("a:moveTo", start),
    ...segments.map((segment) => command(["a:lnTo", "a:quadBezTo", "a:cubicBezTo"][segment.length - 1], segment)),
  ]);
  const properties = [geometryNode(nodes, w, h, false), el("a:noFill"), ...look];
  slide.addShape(name, { x, y, w, h }, null, sketchLine(properties, { x, y, w, h }, style, true), emptyText());
}

const toEmu = ([x, y]: Point): Point => [pxToEmu(x), pxToEmu(y)];

/** Add an open path through the points. */
function addFreeform(
  slide: Slide, name: string | null, points: Point[], connector: ConnectorElement, look: (XmlNode | null)[],
): void {
  const corners = points.map(toEmu);
  const { curved, bezier, corner_radius: radius } = connector;
  addPaths(slide, name, [[[corners[0]], ...pathSegments(corners, curved, bezier, pxToEmu(radius))]], connector.style, look);
}

/** Add a path that jumps over others, as up to three freeforms. */
function addJumpingLine(
  slide: Slide, name: string | null, points: Point[], connector: ConnectorElement, jumps: LineJumps,
): void {
  const paths = jumpPaths(points, jumps, connector.corner_radius).map((path) => path.map((item) => item.map(toEmu)));
  const { style, start_arrow, end_arrow } = connector;
  const [start, end] = [start_arrow, end_arrow].map((arrow) => (arrow && isNativeArrow(arrow) ? arrow : null));
  // Every path of a freeform has the arrowheads, so the ends of a line with gaps are shapes of their own
  const [first, last] = [start ? 1 : 0, paths.length - (end ? 1 : 0)];
  const parts: [Point[][][], Arrow | null, Arrow | null][] = paths.length > 1
    ? [[paths.slice(0, first), start, null], [paths.slice(first, last), null, null], [paths.slice(last), null, end]]
    : [[paths, start, end]];
  for (const [part, startArrow, endArrow] of parts) {
    if (part.length) addPaths(slide, name, part, style, paint(style, startArrow, endArrow));
  }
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
