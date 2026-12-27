/** Boxes that PowerPoint has no shape for: glossy ones, those with a footer or a dot, and unusual swimlanes. */
import { cornerRadius, styleNumber, type StyleValues } from "../data/shapes";
import type { Point } from "../geom/polyline";
import {
  create, GLASS_FILL, Gradient, SHAPE_FILL, SHAPE_STROKE, VectorPart, type Command,
} from "../model/model";
import { parseColor } from "./color";

/** A quadratic curve as a cubic one. */
function quad(x0: number, y0: number, x1: number, y1: number, x2: number, y2: number): Command {
  const k = 2 / 3;
  return ["C", x0 + (x1 - x0) * k, y0 + (y1 - y0) * k, x2 + (x1 - x2) * k, y2 + (y1 - y2) * k, x2, y2];
}

/** A part of an ellipse around (x, y), at most a quarter. Angles in degrees, clockwise from the right. */
export function arc(x: number, y: number, rx: number, ry: number, start: number, end: number): Command {
  const [a, b] = [(start * Math.PI) / 180, (end * Math.PI) / 180];
  const k = (4 / 3) * Math.tan((b - a) / 4);
  return [
    "C", x + rx * (Math.cos(a) - k * Math.sin(a)), y + ry * (Math.sin(a) + k * Math.cos(a)),
    x + rx * (Math.cos(b) + k * Math.sin(b)), y + ry * (Math.sin(b) - k * Math.cos(b)),
    x + rx * Math.cos(b), y + ry * Math.sin(b),
  ];
}

function drawOutline(preset: string | null, w: number, h: number, r: number): Command[] {
  if (preset === "ellipse") {
    const arcs = [180, 270, 0, 90].map((angle) => arc(w / 2, h / 2, w / 2, h / 2, angle, angle + 90));
    return [["M", 0, h / 2], ...arcs, ["Z"]];
  }
  if (r <= 0) return [["M", 0, 0], ["L", w, 0], ["L", w, h], ["L", 0, h], ["Z"]];
  return [
    ["M", 0, r], arc(r, r, r, r, 180, 270), ["L", w - r, 0], arc(w - r, r, r, r, 270, 360),
    ["L", w, h - r], arc(w - r, h - r, r, r, 0, 90), ["L", r, h], arc(r, h - r, r, r, 90, 180), ["Z"],
  ];
}

/** A box within another one that has round corners. It is round where it fills one of them. */
export function cornerBox(
  x: number, y: number, w: number, h: number, outerW: number, outerH: number, radius: number,
): Command[] {
  const [x1, y1] = [x + w, y + h];
  const [atLeft, atTop, atRight, atBottom] = [x, y, outerW - x1, outerH - y1].map((gap) => Math.abs(gap) < 0.01);
  // Only sides with two round corners share their length
  const r = Math.max(Math.min(radius, atLeft && atRight ? w / 2 : w, atTop && atBottom ? h / 2 : h), 0);
  const corners: [corner: Point, isRound: boolean, start: Point, center: Point, angle: number][] = [
    [[x, y], atLeft && atTop, [x, y + r], [x + r, y + r], 180],
    [[x1, y], atRight && atTop, [x1 - r, y], [x1 - r, y + r], 270],
    [[x1, y1], atRight && atBottom, [x1, y1 - r], [x1 - r, y1 - r], 0],
    [[x, y1], atLeft && atBottom, [x + r, y1], [x + r, y1 - r], 90],
  ];
  const commands = corners.flatMap(([corner, isRound, start, center, angle], index): Command[] => {
    const op = index ? "L" : "M";
    return isRound && r ? [[op, ...start], arc(...center, r, r, angle, angle + 90)] : [[op, ...corner]];
  });
  return [...commands, ["Z"]];
}

/** The bright upper half of a glossy box. Its first point is at 40 % of the height. */
function drawShine(preset: string | null, w: number, h: number, radius = 0): VectorPart {
  const level = 0.4 * h;
  const r = Math.min(radius, level);
  let x = 0;
  let top: Command[] = [["L", 0, 0], ["L", w, 0], ["L", w, level]];
  if (preset === "ellipse") {
    const angle = (Math.asin(0.2) * 180) / Math.PI;
    top = [arc(w / 2, h / 2, w / 2, h / 2, 180 + angle, 270), arc(w / 2, h / 2, w / 2, h / 2, 270, 360 - angle)];
    x = (w / 2) * (1 - Math.cos(Math.asin(0.2)));
  } else if (r > 0) {
    top = [["L", 0, r], quad(0, r, 0, 0, r, 0), ["L", w - r, 0], quad(w - r, 0, w, 0, w, r), ["L", w, level]];
  }
  const commands: Command[] = [["M", x, level], ...top, quad(w - x, level, w / 2, 0.7 * h, x, level), ["Z"]];
  return create(VectorPart, { commands, fill: GLASS_FILL });
}

/** The lowest part of a box with round corners. */
function drawFooter(w: number, h: number, size: number, r: number): Command[] {
  const [x, y] = [Math.min(w / 2, r), h - size];
  if (r <= 0) return [["M", 0, y], ["L", 0, h], ["L", w, h], ["L", w, y], ["Z"]];
  if (size >= r) {
    return [
      ["M", 0, y], ["L", 0, h - r], quad(0, h - r, 0, h, x, h), ["L", w - x, h], quad(w - x, h, w, h, w, h - r),
      ["L", w, y], ["Z"],
    ];
  }
  // It starts within the corners
  const share = 1 - Math.sqrt(size / r);
  const [start, bend] = [x * share * share, x * share];
  return [
    ["M", start, y], quad(start, y, bend, h, x, h), ["L", w - x, h], quad(w - x, h, w - bend, h, w - start, y), ["Z"],
  ];
}

/**
 * The parts of a rectangle, rounded rectangle or ellipse with glass=1, a footer or a dot in its center.
 *
 * The list is empty if it has nothing of that. Only boxes can have a footer.
 */
export function boxParts(
  preset: string | null, style: StyleValues, w: number, h: number, strokeWidth: number, hasFill: boolean, isBox: boolean,
): VectorPart[] {
  const r = preset === "roundRect" ? cornerRadius(style, w, h) : 0;
  const parts: VectorPart[] = [];
  const footer = isBox ? Math.min(styleNumber(style, "footerSize", 0), h) : 0;
  if (footer > 0) {
    const color = parseColor(style.footerColor) || SHAPE_STROKE;
    const commands = drawFooter(w, h, footer, r);
    parts.push(create(VectorPart, { commands, fill: color, stroke: color, stroke_width: strokeWidth }));
  }
  const radius = preset === "ellipse" ? Math.min(styleNumber(style, "centerRadius", 0), w / 2, h / 2) : 0;
  if (radius > 0) {
    const arcs = [180, 270, 0, 90].map((angle) => arc(w / 2, h / 2, radius, radius, angle, angle + 90));
    parts.push(create(VectorPart, {
      commands: [["M", w / 2 - radius, h / 2], ...arcs, ["Z"]], fill: parseColor(style.centerColor) || SHAPE_STROKE,
      stroke: style.centerStroke === "1" ? SHAPE_STROKE : null, stroke_width: strokeWidth,
    }));
  }
  if (style.glass === "1" && hasFill) parts.push(drawShine(preset, w, h, r));
  const commands = drawOutline(preset, w, h, r);
  const box = create(VectorPart, { commands, fill: SHAPE_FILL, stroke: SHAPE_STROKE, stroke_width: strokeWidth });
  return parts.length ? [box, ...parts] : [];
}

/** Whether a swimlane has something that a rectangle with a colored header cannot show. */
export function needsParts(style: StyleValues, hasFill: boolean, title: number, r: number): boolean {
  return style.swimlaneHead === "0" || style.swimlaneBody === "0" || style.isCollection === "1" ||
    (style.separatorColor ?? "none") !== "none" || styleNumber(style, "footerSize", 0) > 0 ||
    (style.glass === "1" && hasFill) || directionAngle(style) !== 0 || r > title;
}

/** The parts of a swimlane without a header, of which the line at the top or all others can be hidden. */
export function headlessParts(style: StyleValues, w: number, h: number, strokeWidth: number): VectorPart[] {
  const corners: Point[] = style.horizontal !== "0" ? [[0, 0], [0, h], [w, h], [w, 0]] : [[0, 0], [w, 0], [w, h], [0, h]];
  const draw = (points: Point[], look: Partial<VectorPart>): VectorPart => create(VectorPart, {
    commands: points.map(([x, y], index): Command => [index ? "L" : "M", x, y]), stroke_width: strokeWidth, ...look,
  });
  const parts = [draw(corners, { fill: SHAPE_FILL, stroke: style.swimlaneBody === "0" ? null : SHAPE_STROKE })];
  if (style.swimlaneHead !== "0") parts.push(draw([corners[0], corners[3]], { stroke: SHAPE_STROKE }));
  return parts;
}

/** The header, body and additional lines of a swimlane whose corners have a radius. */
export function swimlaneParts(
  style: StyleValues, w: number, h: number, size: number, bodyFill: string | null, separator: string | null,
  strokeWidth: number, hasFill: boolean, r: number,
): VectorPart[] {
  const isUpright = style.horizontal !== "0"; // The header is at the top
  const [width, height] = isUpright ? [w, h] : [h, w];
  const header = Math.min(size, height);
  const bend = Math.min(width / 2, r);
  // Where the end of the header meets the outline, if it is within the corners
  const isWithin = header < r;
  const share = isWithin ? 1 - Math.sqrt(header / r) : 0;
  const [inset, middle] = [bend * share * share, Math.sqrt(header * r)];

  const orient = (commands: Command[]): Command[] => isUpright ? commands : commands.map(([op, ...values]) =>
    [op, ...values.map((_, index) => values[index ^ 1])] as Command);
  const draw = (commands: Command[], look: Partial<VectorPart>): VectorPart =>
    create(VectorPart, { commands: orient(commands), stroke_width: strokeWidth, ...look });

  let head: Command[] = [["M", 0, header], ["L", 0, 0], ["L", width, 0], ["L", width, header]];
  let start: Command[] = [["M", 0, header]];
  let end: Command[] = [["L", width, header]];
  if (isWithin) {
    const control = bend * share;
    head = [
      ["M", inset, header], quad(inset, header, control, 0, bend, 0), ["L", width - bend, 0],
      quad(width - bend, 0, width - control, 0, width - inset, header),
    ];
    start = [["M", inset, header], quad(inset, header, 0, middle, 0, r)];
    end = [["L", width, r], quad(width, r, width, middle, width - inset, header)];
  } else if (r > 0) {
    head = [
      ["M", 0, header], ["L", 0, r], quad(0, r, 0, 0, bend, 0), ["L", width - bend, 0],
      quad(width - bend, 0, width, 0, width, r), ["L", width, header],
    ];
  }
  const bottom: Command[] = r > 0
    ? [
      ["L", 0, height - r], quad(0, height - r, 0, height, bend, height), ["L", width - bend, height],
      quad(width - bend, height, width, height, width, height - r),
    ]
    : [["L", 0, height], ["L", width, height]];
  const parts = [
    draw(head, { fill: SHAPE_FILL, stroke: style.swimlaneHead === "0" ? null : SHAPE_STROKE }),
    draw([...start, ...bottom, ...end], { fill: bodyFill, stroke: style.swimlaneBody === "0" ? null : SHAPE_STROKE }),
  ];
  if (style.swimlaneLine !== "0") {
    parts.push(draw([["M", inset, header], ["L", width - inset, header]], { stroke: SHAPE_STROKE }));
  }
  const footer = Math.min(styleNumber(style, "footerSize", 0), height - header);
  if (footer > 0) {
    const fill = hasFill ? SHAPE_FILL : bodyFill;
    parts.push(draw(drawFooter(width, height, footer, r), { fill, stroke: SHAPE_STROKE }));
  }
  if (separator) {
    // At the right of an upright swimlane, and at the top of one with its header at the left
    const side = isUpright ? width : 0;
    const [from, by] = isUpright ? [width - inset, width] : [inset, 0];
    const line: Command[] = isWithin
      ? [["M", from, header], quad(from, header, by, middle, by, r), ["L", side, height]]
      : [["M", side, header], ["L", side, height]];
    parts.push(draw(line, { stroke: separator, dashed: true }));
  }
  for (const offset of style.isCollection === "1" ? [-3.6, 0, 3.6] : []) {
    parts.push(create(VectorPart, {
      commands: [["M", w / 2 + offset, h - 12], ["L", w / 2 + offset, h]],
      stroke: SHAPE_STROKE, stroke_width: strokeWidth,
    }));
  }
  if (style.glass === "1" && hasFill) {
    const shine = drawShine("rect", width, header, r);
    parts.push(isUpright ? shine : turnShine(orient(shine.commands), "east"));
  }
  return parts;
}

const DIRECTIONS = ["east", "south", "west", "north"]; // Clockwise

/** How far a shape is turned by its direction (degrees, clockwise). */
export function directionAngle(style: StyleValues): number {
  return Math.max(DIRECTIONS.indexOf(style.direction ?? ""), 0) * 90;
}

/** The direction of a gradient in a shape that is turned by an angle. */
export function turnDirection(direction: string, angle: number): string {
  return DIRECTIONS[(DIRECTIONS.indexOf(direction) + angle / 90) % 4];
}

function turnShine(commands: Command[], direction: string): VectorPart {
  const gradient = create(Gradient, { color: "FFFFFF", direction, start_opacity: 0.9, end_opacity: 0.1 });
  return create(VectorPart, { commands, fill: "FFFFFF", gradient });
}

/** The size of a shape before it is turned by its direction. */
export function turnedSize(style: StyleValues, w: number, h: number): [w: number, h: number] {
  return directionAngle(style) % 180 ? [h, w] : [w, h];
}

type Box = [x: number, y: number, w: number, h: number];

/** The place of a box within a shape of this size after it is turned by the direction of the shape. */
export function turnBox(style: StyleValues, box: Box, w: number, h: number): Box {
  const [x, y, width, height] = box;
  switch (directionAngle(style)) {
    case 90: return [w - y - height, x, height, width];
    case 180: return [w - x - width, h - y - height, width, height];
    case 270: return [y, h - x - width, height, width];
    default: return box;
  }
}

/** Turn the parts of a shape by its direction. The size is the one that it has then. */
export function turnParts(parts: VectorPart[], style: StyleValues, w: number, h: number): VectorPart[] {
  const angle = directionAngle(style);
  if (!angle) return parts;
  return parts.map((part) => {
    const commands = part.commands.map(([op, ...values]) => {
      const points: number[] = [];
      for (let index = 0; index < values.length; index += 2) {
        points.push(...turnBox(style, [values[index]!, values[index + 1]!, 0, 0], w, h).slice(0, 2));
      }
      return [op, ...points] as Command;
    });
    const turned = part.fill === GLASS_FILL ? turnShine(commands, "south") : part;
    const gradient = turned.gradient && create(Gradient, {
      ...turned.gradient, direction: turnDirection(turned.gradient.direction, angle),
    });
    return create(VectorPart, { ...turned, commands, gradient });
  });
}
