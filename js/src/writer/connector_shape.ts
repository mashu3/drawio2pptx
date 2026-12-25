/**
 * Turns connector paths into native PowerPoint connectors and attaches them to shapes,
 * so that connectors follow when a shape is moved in PowerPoint.
 */
import { lookup } from "../data/lookup";
import { distance, type Point } from "../geom/polyline";
import { pxToEmu } from "../geom/units";
import { round } from "../numbers";
import type { Drawn, Frame } from "./slide";
import { el, type XmlNode } from "./xml";

/** Segments of an orthogonal path are allowed to be this much (px) off the axis. */
const AXIS_TOLERANCE = 0.5;
/** Connector geometry is relative to its size, which therefore must not be zero (EMU). */
const MIN_SIZE = 1270;

/**
 * Connection sites of PowerPoint's preset shapes, in the order of their index, as fractions of
 * the shape's width and height. Values follow from presetShapeDefinitions.xml of the OOXML standard.
 */
const FOUR_SIDES: Point[] = [[0.5, 0], [0, 0.5], [0.5, 1], [1, 0.5]];
const ELLIPSE: Point[] = [[0.5, 0], [0.15, 0.15], [0, 0.5], [0.15, 0.85], [0.5, 1], [0.85, 0.85], [1, 0.5], [0.85, 0.15]];
const SITES: Record<string, Point[]> = {
  can: [[0.5, 0.25], [0.5, 0], [0, 0.5], [0.5, 1], [1, 0.5]],
  cloud: [[1, 0.5], [0.5, 1], [0, 0.5], [0.5, 0.06]],
  cube: [[0.6, 0], [0.4, 0.25], [0, 0.62], [0.4, 1], [0.79, 0.62], [1, 0.38]],
  ellipse: ELLIPSE,
  flowChartInputOutput: [[0.6, 0], [0.5, 0], [0.1, 0.5], [0.4, 1], [0.5, 1], [0.9, 0.5]],
  hexagon: [[1, 0.5], [0.79, 1], [0.21, 1], [0, 0.5], [0.21, 0], [0.79, 0]],
  octagon: [[1, 0.29], [1, 0.71], [0.76, 1], [0.24, 1], [0, 0.71], [0, 0.29], [0.24, 0], [0.76, 0]],
  parallelogram: [[0.5, 0], [0.6, 0], [0.9, 0.5], [0.4, 1], [0.5, 1], [0.1, 0.5]],
  pentagon: [[0.5, 0], [0, 0.38], [0.19, 1], [0.5, 1], [0.81, 1], [1, 0.38]],
  rtTriangle: [[0, 0], [0, 0.5], [0, 1], [0.5, 1], [1, 1], [0.5, 0.5]],
  smileyFace: ELLIPSE,
  star5: [[0.5, 0], [0, 0.38], [0.19, 1], [0.81, 1], [1, 0.38]],
  star6: [[1, 0.25], [1, 0.75], [0.5, 1], [0, 0.75], [0, 0.25], [0.5, 0]],
  star8: [[1, 0.5], [0.85, 0.85], [0.5, 1], [0.15, 0.85], [0, 0.5], [0.15, 0.15], [0.5, 0], [0.85, 0.15]],
  triangle: [[0.5, 0], [0.25, 0.5], [0, 1], [0.5, 1], [1, 1], [0.75, 0.5]],
};

/**
 * Return a native connector with the shape of an orthogonal path (px).
 *
 * PowerPoint has elbow connectors with two to five segments. Returns null if the path has
 * another number of segments or is not orthogonal.
 */
export function elbowGeometry(
  points: Point[], curved: boolean,
): { frame: Frame; preset: string; guides: Record<string, number> } | null {
  const segments = points.length - 1;
  if (segments < 2 || segments > 5) return null;
  const startsHorizontal = Math.abs(points[1][1] - points[0][1]) <= AXIS_TOLERANCE;
  for (let index = 0; index < segments; index++) {
    const across = (index % 2 === 0) === startsHorizontal ? 1 : 0;
    if (Math.abs(points[index + 1][across] - points[index][across]) > AXIS_TOLERANCE) return null;
  }

  // PowerPoint's path runs from the top left to the bottom right corner and starts to the right.
  // "along" is the direction of the first segment. Rotating by 90 degrees makes it point down,
  // and the other direction, "across", to the left.
  const [along, across] = startsHorizontal ? [0, 1] : [1, 0];
  const emu = points.map(([x, y]): Point => [pxToEmu(x), pxToEmu(y)]);
  const [start, end] = [emu[0], emu[segments]];
  const flipH = end[along] < start[along];
  const backwards = end[across] < start[across];
  const w = Math.max(Math.abs(end[along] - start[along]), MIN_SIZE);
  const h = Math.max(Math.abs(end[across] - start[across]), MIN_SIZE);

  // Corners between the first and the last segment, relative to the size
  const guides: Record<string, number> = {};
  for (let index = 1; index < segments - 1; index++) {
    const [axis, size, reverse] = index % 2 ? [along, w, flipH] : [across, h, backwards];
    const offset = emu[index][axis] - start[axis];
    guides[`adj${index}`] = round(((reverse ? -offset : offset) / size) * 100000);
  }
  return {
    frame: {
      x: round((start[0] + end[0]) / 2 - w / 2), y: round((start[1] + end[1]) / 2 - h / 2), w, h,
      rotation: startsHorizontal ? 0 : 90, flipH, flipV: backwards === startsHorizontal,
    },
    preset: `${curved ? "curved" : "bent"}Connector${segments}`, guides,
  };
}

/** Positions (EMU) of the connection sites of a shape, by index. */
function connectionSites({ frame, preset }: Drawn): Point[] {
  const angle = ((frame.rotation ?? 0) * Math.PI) / 180;
  const [cos, sin] = [Math.cos(angle), Math.sin(angle)];
  return (lookup(SITES, preset ?? "") ?? FOUR_SIDES).map(([siteX, siteY]) => {
    const x = (frame.flipH ? 0.5 - siteX : siteX - 0.5) * frame.w;
    const y = (frame.flipV ? 0.5 - siteY : siteY - 0.5) * frame.h;
    return [frame.x + frame.w / 2 + x * cos - y * sin, frame.y + frame.h / 2 + x * sin + y * cos];
  });
}

/**
 * Attach the ends of a connector to the nearest connection sites of two shapes. An end without a
 * shape stays free. The path does not change until a shape is moved.
 */
export function attachConnector(ends: XmlNode, points: Point[], source?: Drawn, target?: Drawn): void {
  for (const [tag, shape, [x, y]] of [
    ["a:stCxn", source, points[0]], ["a:endCxn", target, points[points.length - 1]],
  ] as [string, Drawn | undefined, Point][]) {
    if (!shape) continue;
    const distances = connectionSites(shape).map((site) => distance([pxToEmu(x), pxToEmu(y)], site));
    ends.children.push(el(tag, { id: shape.id, idx: distances.indexOf(Math.min(...distances)) }));
  }
}
