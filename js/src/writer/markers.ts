/** Arrowheads that PowerPoint does not have for lines. They are drawn as shapes. */
import { DEFAULT_ARROW_SIZE } from "../data/lines";
import { lookup } from "../data/lookup";
import type { Point } from "../geom/polyline";
import { pxToEmu } from "../geom/units";
import { create, SHAPE_FILL, SHAPE_STROKE, Style, VectorPart, type Arrow, type Command } from "../model/model";
import type { Slide } from "./slide";
import { emptyText } from "./text";
import { writeVectorPart } from "./vector_shape";
import { shadowNode } from "./xml";

// How far a tip has to be moved back (in line widths) so that its outline ends where the connector ends
const ARROW_TIP = 1.118;
const DIAMOND_TIP = 0.7071;
const THIN_DIAMOND_TIP = 0.9862;

/** Distance of the control points of a Bezier curve that is a quarter of a circle. */
const ARC = 0.5523;

/**
 * An arrowhead. Its points count from the end of the connector: how far back along the line, and how far
 * to the side of it.
 */
export interface Marker {
  parts: [commands: Command[], fill: string | null][];
  /** How much shorter the line has to be. */
  cut: number;
}

function path(...points: Point[]): Command[] {
  return points.map((point, index): Command => [index ? "L" : "M", ...point]);
}

function closed(...points: Point[]): Command[] {
  return [...path(...points), ["Z"]];
}

function bar(back: number, half: number): Command[] {
  return path([back, -half], [back, half]);
}

function classic(tip: number, length: number, half: number): Command[] {
  return closed([tip, 0], [tip + length, -half], [tip + length * 0.75, 0], [tip + length, half]);
}

function triangle(tip: number, length: number, half: number): Command[] {
  return closed([tip, 0], [tip + length, -half], [tip + length, half]);
}

function diamond(tip: number, length: number, half: number): Command[] {
  const middle = tip + length / 2;
  return closed([tip, 0], [middle, -half], [tip + length, 0], [middle, half]);
}

function circle(center: number, radius: number): Command[] {
  const arc = radius * ARC;
  const [front, back] = [center - radius, center + radius];
  return [
    ["M", front, 0],
    ["C", front, arc, center - arc, radius, center, radius],
    ["C", center + arc, radius, back, arc, back, 0],
    ["C", back, -arc, center + arc, -radius, center, -radius],
    ["C", center - arc, -radius, front, -arc, front, 0],
    ["Z"],
  ];
}

/** A curve around the end of the line. */
function bowl(half: number, control: number): Command[] {
  return [
    ["M", 0, -half], ["C", control, -half, half, -control, half, 0], ["C", half, control, control, half, 0, half],
  ];
}

/** Return the shape of an arrowhead, or null if draw.io has no such arrowhead. */
export function findMarker(arrow: Arrow, strokeWidth: number, atStart: boolean): Marker | null {
  const size = Math.max(arrow.size ?? DEFAULT_ARROW_SIZE, 1);
  const name = arrow.type.toLowerCase();
  const length = size + strokeWidth;
  const wide = length + 1;
  const half = wide / 2;
  const side = atStart ? -0.5 : 0.5; // Of arrowheads with one half only
  const tip = ARROW_TIP * strokeWidth;
  const diamondTip = DIAMOND_TIP * strokeWidth;
  const thinDiamondTip = THIN_DIAMOND_TIP * strokeWidth;

  const outlines: Record<string, [Command[], number]> = {
    classic: [classic(tip, length, length / 2), tip + length * 0.75],
    classicthin: [classic(tip, length, length / 3), tip + length * 0.75],
    block: [triangle(tip, length, length / 2), tip + length],
    blockthin: [triangle(tip, length, length / 3), tip + length],
    doubleblock: [
      [...triangle(tip, length, length / 2), ...triangle(tip + length, length, length / 2)], tip + length * 2,
    ],
    async: [closed([tip, 0], [tip + length, side * length], [tip + length, 0]), tip + length],
    diamond: [diamond(diamondTip, length, length / 2), diamondTip + length],
    diamondthin: [diamond(thinDiamondTip, length, length / 3.4), thinDiamondTip + length],
    mermaidextension: [triangle(0, length, (length * 6) / 17), length],
    mermaiddiamond: [diamond(0, length, (length * 6) / 17), length],
    box: [closed([0, -half], [0, half], [wide, half], [wide, -half]), wide],
    oval: [circle(0, size / 2), size / 2],
    circle: [circle(length, length), length * 2],
    circleplus: [
      [...circle(length, length), ...path([0, 0], [length * 2, 0]), ...bar(length, length)], length * 2,
    ],
  };
  const outline = lookup(outlines, name);
  if (outline) return { parts: [[outline[0], arrow.filled ? SHAPE_FILL : null]], cut: outline[1] };

  if (name === "open" || name === "openthin") {
    const spread = length / (name === "openthin" ? 3 : 2);
    return { parts: [[path([tip + length, -spread], [tip, 0], [tip + length, spread]), null]], cut: tip * 2 };
  }

  const fork = path([0, -half], [wide, 0], [0, half]);
  const dot = circle(half, size / 2);
  const slash = path([half, -half], [wide + half, half]);
  const lines: Record<string, Command[]> = {
    dash: slash,
    cross: [...slash, ...path([half, half], [wide + half, -half])],
    basedash: bar(0, half),
    openasync: path([0, 0], [length, side * length]),
    erone: bar(half, half),
    ermandone: [...bar(half, half), ...bar(wide, half)],
    ermany: fork,
    eronetomany: [...fork, ...bar(wide, half)],
    sysmlx: [...path([-half, -half], [half, half]), ...path([-half, half], [half, -half])],
    sysmlpackcont: [...bar(half, half), ...dot],
    sysmlreqint: dot,
    sysmlprovint: bowl(half, half * ARC),
  };
  const line = lookup(lines, name);
  if (line) return { parts: [[line, null]], cut: 0 };
  if (name === "halfcircle") return { parts: [[bowl(wide, (wide * 2) / 3), null]], cut: wide };

  if (["erzerotomany", "erzerotoone", "manyoptional"].includes(name)) {
    const ring = circle(wide * 1.5, size / 2);
    let mark = name === "erzerotoone" ? bar(half, half) : fork;
    if (arrow.filled && name !== "manyoptional") {
      return { parts: [[ring, "FFFFFF"], [mark, null]], cut: 0 }; // The line ends behind the circle
    }
    mark = [...mark, ...path([wide, 0], [0, 0])];
    const cut = wide * 2 - strokeWidth / 2;
    return { parts: arrow.filled ? [[ring, SHAPE_FILL], [mark, null]] : [[[...ring, ...mark], null]], cut };
  }

  if (name === "sysmlfound") return { parts: [[dot, SHAPE_FILL]], cut: 0 };
  if (name === "sysmllost") {
    const head = path([wide + half, -half], [half, 0], [wide + half, half]);
    return { parts: [[head, null], [dot, SHAPE_FILL]], cut: 0 };
  }
  return null;
}

/** Apply a function to all points of a path. */
function mapPoints(commands: Command[], move: (point: Point) => Point): Command[] {
  return commands.map(([op, ...values]) => {
    const moved = [];
    for (let index = 0; index < values.length; index += 2) moved.push(...move([values[index]!, values[index + 1]!]));
    return [op, ...moved] as Command;
  });
}

/** Draw an arrowhead at the end of a line with the given direction (a vector of length 1). */
export function addMarker(
  slide: Slide, name: string, arrow: Arrow, marker: Marker, [x, y]: Point, [dx, dy]: Point, style: Style,
): void {
  const paths = marker.parts.map(([commands, fill]) => ({
    fill, commands: mapPoints(commands, ([back, side]) => [x - back * dx + side * dy, y - back * dy - side * dx]),
  }));
  const [xs, ys]: [number[], number[]] = [[], []];
  for (const { commands } of paths) {
    mapPoints(commands, (point) => {
      xs.push(point[0]);
      ys.push(point[1]);
      return point;
    });
  }
  const [left, top] = [Math.min(...xs), Math.min(...ys)];
  const [w, h] = [Math.max(...xs) - left, Math.max(...ys) - top];
  const frame = { x: pxToEmu(left), y: pxToEmu(top), w: pxToEmu(w), h: pxToEmu(h) };

  const { stroke, stroke_width, stroke_opacity } = style;
  const painted = create(Style, {
    fill: arrow.fill ?? stroke, fill_pattern: arrow.pattern, stroke: arrow.stroke ?? stroke,
    fill_opacity: arrow.fill_opacity ?? stroke_opacity, stroke_opacity,
  });
  const add = () => paths.forEach(({ commands, fill }, index) => {
    const moved = mapPoints(commands, (point) => [point[0] - left, point[1] - top]);
    const part = create(VectorPart, { commands: moved, fill, stroke: SHAPE_STROKE, stroke_width });
    const properties = [...writeVectorPart(part, painted, frame.w, frame.h), shadowNode(null)];
    slide.addShape(paths.length > 1 ? `${name}:${index}` : name, frame, null, properties, emptyText());
  });
  if (paths.length > 1) slide.addGroup(name, frame, add);
  else add();
}
