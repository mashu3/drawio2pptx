/** Boxes that PowerPoint has no shape for: glossy ones, and swimlanes that lack a part of their frame. */
import { cornerRadius, type StyleValues } from "../data/shapes";
import type { Point } from "../geom/polyline";
import { create, GLASS_FILL, SHAPE_FILL, SHAPE_STROKE, VectorPart, type Command } from "../model/model";

/** A quadratic curve as a cubic one. */
function quad(x0: number, y0: number, x1: number, y1: number, x2: number, y2: number): Command {
  const k = 2 / 3;
  return ["C", x0 + (x1 - x0) * k, y0 + (y1 - y0) * k, x2 + (x1 - x2) * k, y2 + (y1 - y2) * k, x2, y2];
}

/** A part of an ellipse around (x, y), at most a quarter. Angles in degrees, clockwise from the right. */
function arc(x: number, y: number, rx: number, ry: number, start: number, end: number): Command {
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

/** The parts of a rectangle, rounded rectangle or ellipse with glass=1. */
export function glossyParts(
  preset: string | null, style: StyleValues, w: number, h: number, strokeWidth: number,
): VectorPart[] {
  const r = preset === "roundRect" ? cornerRadius(style, w, h) : 0;
  const box = create(VectorPart, {
    commands: drawOutline(preset, w, h, r), fill: SHAPE_FILL, stroke: SHAPE_STROKE, stroke_width: strokeWidth,
  });
  return [box, drawShine(preset, w, h, r)];
}

/** Whether a swimlane has something that a rectangle with a colored header cannot show. */
export function needsParts(style: StyleValues, hasFill: boolean): boolean {
  return style.swimlaneHead === "0" || style.swimlaneBody === "0" || style.isCollection === "1" ||
    (style.separatorColor ?? "none") !== "none" || (style.glass === "1" && hasFill);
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

/** The header, body and additional lines of a swimlane. */
export function swimlaneParts(
  style: StyleValues, w: number, h: number, size: number, bodyFill: string | null, separator: string | null,
  strokeWidth: number, hasFill: boolean,
): VectorPart[] {
  const isUpright = style.horizontal !== "0"; // The header is at the top
  const [width, height] = isUpright ? [w, h] : [h, w];
  const header = Math.min(size, height);
  const draw = (points: Point[], look: Partial<VectorPart>): VectorPart => create(VectorPart, {
    commands: points.map(([x, y], index): Command => isUpright ? [index ? "L" : "M", x, y] : [index ? "L" : "M", y, x]),
    stroke_width: strokeWidth, ...look,
  });
  const box = (end: number, fill: string | null, border: string | undefined) =>
    draw([[0, header], [0, end], [width, end], [width, header]], { fill, stroke: border === "0" ? null : SHAPE_STROKE });
  const parts = [box(0, SHAPE_FILL, style.swimlaneHead), box(height, bodyFill, style.swimlaneBody)];
  if (style.swimlaneLine !== "0") parts.push(draw([[0, header], [width, header]], { stroke: SHAPE_STROKE }));
  if (separator) {
    const side = isUpright ? width : 0;
    parts.push(draw([[side, header], [side, height]], { stroke: separator, dashed: true }));
  }
  for (const offset of style.isCollection === "1" ? [-3.6, 0, 3.6] : []) {
    parts.push(create(VectorPart, {
      commands: [["M", w / 2 + offset, h - 12], ["L", w / 2 + offset, h]],
      stroke: SHAPE_STROKE, stroke_width: strokeWidth,
    }));
  }
  if (style.glass === "1" && hasFill) {
    parts.push(isUpright ? drawShine("rect", w, header) : drawShine("rect", header, h));
  }
  return parts;
}
