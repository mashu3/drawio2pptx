/** The outlines of draw.io's arrowheads. */
import { DEFAULT_ARROW_SIZE } from "../data/lines";
import { lookup } from "../data/lookup";
import type { Point } from "./polyline";
import { SHAPE_FILL, type Arrow, type Command } from "../model/model";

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
export function findMarker(arrow: Arrow, lineWidth: number, atStart: boolean): Marker | null {
  const strokeWidth = arrow.line_width ?? lineWidth;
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
export function mapPoints(commands: Command[], move: (point: Point) => Point): Command[] {
  return commands.map(([op, ...values]) => {
    const moved = [];
    for (let index = 0; index < values.length; index += 2) moved.push(...move([values[index]!, values[index + 1]!]));
    return [op, ...moved] as Command;
  });
}

/** The paths of an arrowhead at the end of a line with the given direction (a vector of length 1). */
export function placeMarker(marker: Marker, [x, y]: Point, [dx, dy]: Point): Marker["parts"] {
  return marker.parts.map(([commands, fill]) => [
    mapPoints(commands, ([back, side]) => [x - back * dx + side * dy, y - back * dy - side * dx]), fill,
  ]);
}
