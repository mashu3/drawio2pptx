/**
 * Draws lines as if by hand.
 *
 * Newer versions of PowerPoint show them instead of the exact outline, which the shape keeps. Others show the
 * exact one.
 */
import { lookup } from "../data/lookup";
import type { Point } from "../geom/polyline";
import { pxToEmu } from "../geom/units";
import type { Style } from "../model/model";
import type { Frame } from "./slide";
import { descendants, el, type XmlNode } from "./xml";

const NS_SKETCH = "http://schemas.microsoft.com/office/drawing/2018/sketchyshapes";
const URI = "{C807C97D-BFC1-408E-A445-0C87EB9F89A2}";

/** How far (px) lines are off at most. */
const OFFSET = 1.5;
/** Control points of a quarter of a circle, as a part of its radius. */
const KAPPA = 0.5523;

/** The start of a path, then the control points and end of each line or curve. */
type Path = Point[][];

const CURVES = ["a:lnTo", "a:quadBezTo", "a:cubicBezTo"];

/** Numbers from -1 to 1 that are the same in every conversion, and in the Python version. */
class Random {
  state: number;

  constructor(seed: number) {
    this.state = (seed % 2147483646) + 1;
  }

  next(): number {
    this.state = (this.state * 48271) % 2147483647;
    return (this.state / 2147483647) * 2 - 1;
  }
}

/** A quarter of an ellipse from a point. It starts to the side, or up or down if it is turned. */
function arc(x: number, y: number, dx: number, dy: number, turned: boolean): Point[] {
  return turned
    ? [[x, y + dy * KAPPA], [x + dx * (1 - KAPPA), y + dy], [x + dx, y + dy]]
    : [[x + dx * KAPPA, y], [x + dx, y + dy * (1 - KAPPA)], [x + dx, y + dy]];
}

function polygon(...points: Point[]): Path {
  return [...points, points[0]].map((point) => [point]);
}

function ellipse(w: number, h: number): Path {
  const [x, y] = [w / 2, h / 2];
  return [
    [[0, y]], arc(0, y, x, -y, true), arc(x, 0, x, y, false), arc(w, y, -x, y, true), arc(x, h, -x, -y, false),
  ];
}

function roundBox(w: number, h: number, r: number): Path {
  return [
    [[0, r]], arc(0, r, r, -r, true), [[w - r, 0]], arc(w - r, 0, r, r, false),
    [[w, h - r]], arc(w, h - r, -r, r, true), [[r, h]], arc(r, h, -r, -r, false), [[0, r]],
  ];
}

function slanted(w: number, h: number, x: number, both: boolean): Path {
  return polygon([x, 0], [both ? w - x : w, 0], [both ? w : w - x, h], [0, h]);
}

function hexagon(w: number, h: number, x: number): Path {
  return polygon([x, 0], [w - x, 0], [w, h / 2], [w - x, h], [x, h], [0, h / 2]);
}

/** The path of an elbow connector. Its corners are at these parts of the width and height, in turn. */
function elbow(w: number, h: number, corners: number[]): Path {
  const points: Point[] = [[0, 0]];
  for (const [index, part] of corners.entries()) {
    const [x, y] = points[index];
    points.push(index % 2 ? [x, h * part] : [w * part, y]);
  }
  return points.map((point) => [point]);
}

/** Outlines of the shapes of PowerPoint, by their size and adjustments. Those of others stay exact. */
const OUTLINES: Record<string, (w: number, h: number, values: number[]) => Path> = {
  rect: (w, h) => polygon([0, 0], [w, 0], [w, h], [0, h]),
  ellipse,
  diamond: (w, h) => polygon([w / 2, 0], [w, h / 2], [w / 2, h], [0, h / 2]),
  roundRect: (w, h, values) => roundBox(w, h, Math.min(w, h) * Math.min(values[0], 0.5)),
  triangle: (w, h, values) => polygon([w * values[0], 0], [w, h], [0, h]),
  parallelogram: (w, h, values) => slanted(w, h, Math.min(Math.min(w, h) * values[0], w), false),
  trapezoid: (w, h, values) => slanted(w, h, Math.min(Math.min(w, h) * values[0], w / 2), true),
  hexagon: (w, h, values) => hexagon(w, h, Math.min(Math.min(w, h) * values[0], w / 2)),
  line: (w, h) => [[[0, 0]], [[w, h]]],
  bentConnector2: (w, h) => elbow(w, h, [1, 1]),
  bentConnector3: (w, h, values) => elbow(w, h, [values[0], 1, 1]),
  bentConnector4: (w, h, values) => elbow(w, h, [values[0], values[1], 1, 1]),
  bentConnector5: (w, h, values) => elbow(w, h, [values[0], values[1], values[2], 1, 1]),
};
const DEFAULTS: Record<string, number> = {
  roundRect: 0.16667, triangle: 0.5, parallelogram: 0.25, trapezoid: 0.25, hexagon: 0.25,
};

function readPreset(preset: XmlNode, w: number, h: number): Path[] {
  const name = String(preset.attributes.prst);
  const guides = descendants(preset).filter((node) => node.name === "a:gd");
  const values = guides.map(({ attributes }) => Number(String(attributes.fmla).slice(4)) / 100000);
  const outline = lookup(OUTLINES, name);
  return outline ? [outline(w, h, [...values, lookup(DEFAULTS, name) ?? 0.5, 0.5, 0.5])] : [];
}

const isSame = ([x1, y1]: Point, [x2, y2]: Point) => x1 === x2 && y1 === y2;

/** The parts of a path of a freeform. */
function readPath(node: XmlNode): Path[] {
  const paths: Path[] = [];
  for (const command of node.children as XmlNode[]) {
    const points = (command.children as XmlNode[]).map(({ attributes: { x, y } }): Point => [Number(x), Number(y)]);
    const path = paths[paths.length - 1];
    if (command.name === "a:moveTo") {
      paths.push([points]);
    } else if (command.name !== "a:close") {
      path.push(points);
    } else {
      const last = path[path.length - 1];
      if (!isSame(last[last.length - 1], path[0][0])) path.push(path[0]);
    }
  }
  return paths.filter((path) => path.length > 1);
}

/**
 * Draw a path by hand.
 *
 * Each side of a shape is a stroke of its own, so that they cross at the corners. Lines are one stroke, and
 * keep their ends for the arrowheads.
 */
function shake(path: Path, random: Random, isLine: boolean): Path[] {
  const strokes: Path[] = [[path[0]]];
  const limit = pxToEmu(OFFSET);
  const move = ([x, y]: Point, size: number): Point => [x + random.next() * size, y + random.next() * size];
  let [start] = path[0];
  for (const [index, segment] of path.slice(1).entries()) {
    const end = segment[segment.length - 1];
    const [dx, dy] = [end[0] - start[0], end[1] - start[1]];
    const size = Math.min(limit, Math.sqrt(dx ** 2 + dy ** 2) / 10);
    const controls: Point[] = segment.length === 1
      ? [[start[0] + dx * 0.3, start[1] + dy * 0.3], [start[0] + dx * 0.7, start[1] + dy * 0.7]]
      : segment.slice(0, -1);
    const moved = controls.map((point) => move(point, size));
    if (!isLine) strokes.push([[move(start, size * 0.7)]]);
    const isEnd = isLine && index === path.length - 2;
    strokes[strokes.length - 1].push([...moved, isEnd ? end : move(end, size * 0.7)]);
    start = end;
  }
  return strokes.filter((stroke) => stroke.length > 1);
}

function pathNode(paths: Path[], w: number, h: number, attributes: XmlNode["attributes"]): XmlNode {
  const command = (tag: string, points: Point[]) =>
    el(tag, {}, ...points.map(([x, y]) => el("a:pt", { x: Math.floor(x + 0.5), y: Math.floor(y + 0.5) })));
  return el("a:path", { w, h, ...attributes }, ...paths.flatMap(([start, ...segments]) => [
    command("a:moveTo", start), ...segments.map((segment) => command(CURVES[segment.length - 1], segment)),
  ]));
}

/** Draw the outline of a shape with these properties by hand, if its style says so. */
export function sketchLine(
  properties: (XmlNode | null)[], { x, y, w, h }: Frame, style: Style, isLine = false,
): (XmlNode | null)[] {
  if (!style.sketch || !style.stroke) return properties;
  const find = (name: string) => properties.find((node) => node?.name === name);
  const preset = find("a:prstGeom");
  // Areas to fill, and lines to draw
  let areas: Path[] = [];
  let lines: Path[] = [];
  if (preset) {
    areas = lines = readPreset(preset, w, h);
  } else {
    for (const node of descendants(find("a:custGeom")!).filter(({ name }) => name === "a:path")) {
      const paths = readPath(node);
      if (node.attributes.fill !== "none") areas.push(...paths);
      if (node.attributes.stroke !== 0) lines.push(...paths);
    }
  }
  if (!lines.length) return properties;

  const random = new Random(Math.abs(x) * 31 + Math.abs(y));
  const seed = random.state;
  const strokes = [0, 1].flatMap(() => lines.flatMap((path) => shake(path, random, isLine)));
  const geometry = el(
    "a:custGeom", {}, el("a:avLst"), el("a:gdLst"), el("a:ahLst"), el("a:cxnLst"),
    el("a:rect", { l: 0, t: 0, r: "r", b: "b" }),
    el(
      "a:pathLst", {}, !isLine && areas.length ? pathNode(areas, w, h, { stroke: 0 }) : null,
      pathNode(strokes, w, h, { fill: "none" }),
    ),
  );
  const kind = isLine ? "ask:lineSketchFreehand" : "ask:lineSketchScribble";
  const extension = el("a:extLst", {}, el("a:ext", { uri: URI }, el(
    "ask:lineSketchStyleProps", { "xmlns:ask": NS_SKETCH, sd: seed }, geometry, el("ask:type", {}, el(kind)),
  )));
  return properties.map((node) => (
    node?.name === "a:ln" ? { ...node, children: [...node.children, extension] } : node
  ));
}
