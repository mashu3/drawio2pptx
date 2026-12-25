/** Writes vector parts as native PowerPoint freeform shapes (DrawingML custGeom). */
import { lookup } from "../data/lookup";
import { pxToEmu } from "../geom/units";
import { SHAPE_FILL, SHAPE_STROKE, type Command, type Style, type VectorPart } from "../model/model";
import { colorNode, el, fillNode, type XmlNode } from "./xml";

const COMMAND_TAGS = { M: "a:moveTo", L: "a:lnTo", C: "a:cubicBezTo" };
const GRADIENT_ANGLE: Record<string, number> = { east: 0, south: 90, west: 180, north: 270 };

/** Connection sites, in the order of the ones of a rectangle: top, left, bottom, right. */
const SITES = [["3cd4", "hc", "t"], ["cd2", "l", "vc"], ["cd4", "hc", "b"], ["0", "r", "vc"]];

function resolveColor(color: string | null, style: Style): string | null {
  if (color === SHAPE_FILL) return style.fill;
  return color === SHAPE_STROKE ? style.stroke : color;
}

function gradientNode(start: string, end: string, direction: string | null, alpha: number): XmlNode {
  const angle = lookup(GRADIENT_ANGLE, (direction ?? "").toLowerCase()) ?? 90;
  return el(
    "a:gradFill", { rotWithShape: 1 },
    el(
      "a:gsLst", {}, el("a:gs", { pos: 0 }, colorNode(start, alpha)), el("a:gs", { pos: 100000 }, colorNode(end, alpha)),
    ),
    el("a:lin", { ang: angle * 60000, scaled: 0 }),
  );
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
  const sites = SITES.map(([ang, x, y]) => el("a:cxn", { ang }, el("a:pos", { x, y })));
  const [l, t] = hasSites ? ["0", "0"] : ["l", "t"];
  return el(
    "a:custGeom", {}, el("a:avLst"), el("a:gdLst"), el("a:ahLst"), el("a:cxnLst", {}, ...(hasSites ? sites : [])),
    el("a:rect", { l, t, r: "r", b: "b" }), el("a:pathLst", {}, el("a:path", { w, h }, ...path)),
  );
}

/** The geometry, fill and line of a part of a shape with the given size (EMU). */
export function writeVectorPart(part: VectorPart, style: Style, w: number, h: number): XmlNode[] {
  const fill = resolveColor(part.fill, style);
  const fillOpacity = part.fill_alpha * style.fill_opacity;
  const isGradient = fill && part.fill === SHAPE_FILL && style.gradient_color;
  return [
    geometryNode(part.commands.map(commandNode), w, h, true),
    isGradient
      ? gradientNode(fill, style.gradient_color!, style.gradient_direction, fillOpacity)
      : fillNode(fill, fillOpacity),
    el(
      "a:ln", { w: pxToEmu(part.stroke_width) },
      fillNode(resolveColor(part.stroke, style), part.stroke_alpha * style.stroke_opacity),
      part.dashed ? el("a:prstDash", { val: "dash" }) : null,
    ),
  ];
}
