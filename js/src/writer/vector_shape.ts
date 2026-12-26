/** Writes vector parts as native PowerPoint freeform shapes (DrawingML custGeom). */
import { EMU_PER_PX, pxToEmu } from "../geom/units";
import {
  create, GLASS_FILL, Gradient, SHAPE_FILL, SHAPE_STROKE, type Command, type ShapeElement, type Style, type VectorPart,
} from "../model/model";
import { flatten } from "../stencil/winding";
import type { Frame } from "./slide";
import { el, fillNode, glassFillNode, lineDetails, partGradientNode, shapeFillNode, type XmlNode } from "./xml";

const COMMAND_TAGS = { M: "a:moveTo", L: "a:lnTo", C: "a:cubicBezTo" };

/** Connection sites, in the order of the ones of a rectangle: top, left, bottom, right. */
const SITES = [["3cd4", "hc", "t"], ["cd2", "l", "vc"], ["cd4", "hc", "b"], ["0", "r", "vc"]];

function resolveColor(color: string | null, style: Style): string | null {
  if (color === SHAPE_FILL) return style.fill;
  return color === SHAPE_STROKE ? style.stroke : color;
}

function commandNode([op, ...values]: Command): XmlNode {
  if (op === "Z") return el("a:close");
  const points: XmlNode[] = [];
  for (let index = 0; index < values.length; index += 2) {
    points.push(el("a:pt", { x: pxToEmu(values[index]!), y: pxToEmu(values[index + 1]!) }));
  }
  return el(COMMAND_TAGS[op], {}, ...points);
}

/** A path of its own. The size (EMU) is the unit of the path: some viewers do not scale path coordinates. */
export function geometryNode(path: XmlNode[], w: number, h: number, hasSites: boolean): XmlNode {
  return customGeometry([el("a:path", { w, h }, ...path)], hasSites);
}

function customGeometry(paths: XmlNode[], hasSites: boolean): XmlNode {
  const sites = SITES.map(([ang, x, y]) => el("a:cxn", { ang }, el("a:pos", { x, y })));
  const [l, t] = hasSites ? ["0", "0"] : ["l", "t"];
  return el(
    "a:custGeom", {}, el("a:avLst"), el("a:gdLst"), el("a:ahLst"), el("a:cxnLst", {}, ...(hasSites ? sites : [])),
    el("a:rect", { l, t, r: "r", b: "b" }), el("a:pathLst", {}, ...paths),
  );
}

/** A box with a radius for each corner, clockwise from the top left. */
function boxCommands(x0: number, y0: number, x1: number, y1: number, radii: number[]): Command[] {
  const commands: Command[] = [];
  const corners = [[x0, y0, 0, 1], [x1, y0, -1, 0], [x1, y1, 0, -1], [x0, y1, 1, 0]];
  for (const [index, [x, y, dx, dy]] of corners.entries()) {
    const r = Math.max(0, Math.min(radii[index], x1 - x0, y1 - y0));
    commands.push([index ? "L" : "M", x + dx * r, y + dy * r]);
    // The curve leaves the corner at a right angle, and its control points are at 0.4477 of the radius
    const k = 0.4477 * r;
    if (r) commands.push(["C", x + dx * k, y + dy * k, x + dy * k, y - dx * k, x + dy * r, y - dx * r]);
  }
  return [...commands, ["Z"]];
}

/** The fill of a shape for an outline inside of it. As in draw.io, a gradient covers only the outline. */
function outlineFillNode(commands: Command[], style: Style, w: number, h: number, opacity = 1): XmlNode {
  const direction = (style.gradient_direction ?? "").toLowerCase();
  const isAcross = direction === "east" || direction === "west";
  const size = isAcross ? w : h;
  let [low, high] = [Infinity, -Infinity];
  for (const outline of flatten(commands, 2)) {
    for (const point of outline) {
      const value = point[isAcross ? 0 : 1];
      [low, high] = [Math.min(low, value), Math.max(high, value)];
    }
  }
  if (!style.fill || !style.gradient_color || !size || low > high || direction === "radial") {
    return shapeFillNode(style, opacity);
  }
  return partGradientNode(style.fill, create(Gradient, {
    color: style.gradient_color, direction: isAcross || direction === "north" ? direction : "south",
    start: low / size, end: high / size,
  }), opacity * style.fill_opacity);
}

/**
 * The geometry and fill of a swimlane of which only the header or only the body is filled.
 *
 * PowerPoint blurs gradients with two stops at almost the same place, so they cannot be used for this.
 */
export function partlyFilledBox(
  { w, h, header, preset, adjustments, style }: ShapeElement, frame: Frame, isHeader: boolean, hasOutline = true,
): XmlNode[] {
  const { horizontal } = header!;
  const size = Math.min(header!.size, horizontal ? h : w);
  const r = preset === "roundRect" ? adjustments[0] * Math.min(w, h) : 0;
  const boxes = horizontal
    ? [boxCommands(0, 0, w, size, [r, r, 0, 0]), boxCommands(0, size, w, h, [0, 0, r, r])]
    : [boxCommands(0, 0, size, h, [r, 0, 0, r]), boxCommands(size, 0, w, h, [0, r, r, 0])];
  const bounds = { w: frame.w, h: frame.h };
  const filled = boxes[isHeader ? 0 : 1];
  const geometry = customGeometry([
    el("a:path", { ...bounds, stroke: 0 }, ...filled.map(commandNode)),
    ...(hasOutline
      ? [el("a:path", { ...bounds, fill: "none" }, ...boxCommands(0, 0, w, h, [r, r, r, r]).map(commandNode))]
      : []),
  ], true);
  return [
    geometry, isHeader ? outlineFillNode(filled, style, w, h) : fillNode(header!.body_fill, style.fill_opacity),
  ];
}

function partFillNode(part: VectorPart, style: Style, w: number, h: number): XmlNode {
  const color = resolveColor(part.fill, style);
  const opacity = part.fill_alpha * style.fill_opacity;
  if (part.gradient && color) return partGradientNode(color, part.gradient, opacity);
  if (part.fill === SHAPE_FILL) {
    return outlineFillNode(part.commands, style, w / EMU_PER_PX, h / EMU_PER_PX, part.fill_alpha);
  }
  // The path starts at 40 % of the height of the glass, and the color ends at 60 %
  if (part.fill === GLASS_FILL) return glassFillNode((1.5 * pxToEmu(part.commands[0][2]!)) / h, style.fill_opacity);
  return fillNode(color, opacity);
}

/** The geometry, fill and line of a part of a shape with the given size (EMU). */
export function writeVectorPart(part: VectorPart, style: Style, w: number, h: number): XmlNode[] {
  const { cap, nodes } = lineDetails(style, part.dashed ? "dash" : null);
  return [
    geometryNode(part.commands.map(commandNode), w, h, true),
    partFillNode(part, style, w, h),
    el(
      "a:ln", { w: pxToEmu(part.stroke_width), cap },
      fillNode(resolveColor(part.stroke, style), part.stroke_alpha * style.stroke_opacity),
      ...nodes,
    ),
  ];
}
