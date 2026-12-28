/** Builds XML, and the parts of DrawingML that shapes and connectors have in common. */
import { NOT_IN_XML } from "../streams";
import { FILL_PATTERNS, mapDashPattern } from "../data/lines";
import { lookup } from "../data/lookup";
import { lineWidthToEmu, pxToEmu } from "../geom/units";
import type { Gradient, Shadow, Style } from "../model/model";
import { modulo, round } from "../numbers";

const NAMESPACES = {
  "xmlns:a": "http://schemas.openxmlformats.org/drawingml/2006/main",
  "xmlns:p": "http://schemas.openxmlformats.org/presentationml/2006/main",
  "xmlns:r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
};

export interface XmlNode {
  name: string;
  attributes: Record<string, string | number | null>;
  children: (XmlNode | string)[];
}

/** Create an element. Attributes and children that are null are left out. */
export function el(
  name: string, attributes: XmlNode["attributes"] = {}, ...children: (XmlNode | string | null)[]
): XmlNode {
  return { name, attributes, children: children.filter((child) => child !== null) };
}

/** Return an element and all elements inside of it. */
export function descendants(node: XmlNode): XmlNode[] {
  return [node, ...node.children.flatMap((child) => (typeof child === "string" ? [] : descendants(child)))];
}

/** Escape text. Characters that XML does not allow are left out. */
function escape(text: string): string {
  return text
    .replace(NOT_IN_XML, "")
    .replaceAll("&", "&amp;").replaceAll("<", "&lt;").replaceAll(">", "&gt;").replaceAll('"', "&quot;")
    .replace(/[\t\n\r]/g, (char) => `&#${char.charCodeAt(0)};`);
}

function toText({ name, attributes, children }: XmlNode): string {
  const values = Object.entries(attributes).filter(([, value]) => value !== null);
  const start = [name, ...values.map(([key, value]) => `${key}="${escape(String(value))}"`)].join(" ");
  const content = children.map((child) => (typeof child === "string" ? escape(child) : toText(child))).join("");
  return content ? `<${start}>${content}</${name}>` : `<${start}/>`;
}

/** Write the root element of a file. */
export function serialize(root: XmlNode): string {
  const attributes = root.name.includes(":") ? { ...NAMESPACES, ...root.attributes } : root.attributes;
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n${toText({ ...root, attributes })}`;
}

export function colorNode(color: string, opacity = 1): XmlNode {
  const alpha = opacity < 1 ? el("a:alpha", { val: round(Math.max(opacity, 0) * 100000) }) : null;
  return el("a:srgbClr", { val: color }, alpha);
}

/** A fill of one color, or an explicit "no fill" for null. */
export function fillNode(color: string | null, opacity = 1): XmlNode {
  return color === null ? el("a:noFill") : el("a:solidFill", {}, colorNode(color, opacity));
}

const GRADIENT_ANGLES: Record<string, number> = { east: 0, south: 90, west: 180, north: 270 };

/** Position (0 to 1), red, green and blue (0 to 255), and opacity. */
type Stop = [position: number, color: number[], opacity: number];

/** How far (of 255) a color may be from the one in draw.io before a gradient gets another stop. */
const VISIBLE = 15;

function toLight(value: number): number {
  const part = value / 255;
  return part <= 0.04045 ? part / 12.92 : ((part + 0.055) / 1.055) ** 2.4;
}

function fromLight(light: number): number {
  return 255 * (light <= 0.0031308 ? light * 12.92 : 1.055 * light ** (1 / 2.4) - 0.055);
}

/**
 * Return the stops that are needed between two others, without the last one.
 *
 * PowerPoint mixes the light of colors, which makes the middle of a gradient brighter than in browsers.
 */
function mixStops(first: Stop, last: Stop): Stop[] {
  const middle = first[1].map((value, index) => (value + last[1][index]) / 2);
  const shown = first[1].map((value, index) => fromLight((toLight(value) + toLight(last[1][index])) / 2));
  if (middle.every((value, index) => Math.abs(value - shown[index]) <= VISIBLE)) return [first];
  const stop: Stop = [(first[0] + last[0]) / 2, middle, (first[2] + last[2]) / 2];
  return [...mixStops(first, stop), ...mixStops(stop, last)];
}

/** The colors of a gradient. Both ends are a position (0 to 1), a color and an opacity. */
function stopsNode(...ends: [number, string, number][]): XmlNode {
  const [first, last] = ends.map(([position, color, opacity]): Stop => [
    position, [0, 2, 4].map((index) => Number.parseInt(color.slice(index, index + 2), 16)), opacity,
  ]);
  return el("a:gsLst", {}, ...[...mixStops(first, last), last].map(([position, values, opacity]) => {
    const color = values.map((value) => round(value).toString(16).padStart(2, "0")).join("").toUpperCase();
    return el("a:gs", { pos: round(position * 100000) }, colorNode(color, opacity));
  }));
}

/** A white that fades out downwards. */
export function glassFillNode(opacity: number): XmlNode {
  return el(
    "a:gradFill", { rotWithShape: 1 }, stopsNode([0, "FFFFFF", 0.9 * opacity], [1, "FFFFFF", 0.1 * opacity]),
    el("a:lin", { ang: 5400000, scaled: 0 }),
  );
}

/** The gradient of a part. PowerPoint fits gradients to the outline that is filled, not to the whole shape. */
export function partGradientNode(color: string, gradient: Gradient, opacity: number): XmlNode {
  const { direction } = gradient;
  const ends: [string, number][] = [
    [color, gradient.start_opacity * opacity], [gradient.color, gradient.end_opacity * opacity],
  ];
  if (direction === "north" || direction === "west") ends.reverse();
  const ang = direction === "east" || direction === "west" ? 0 : 5400000;
  return el(
    "a:gradFill", { rotWithShape: 1 }, stopsNode([0, ...ends[0]], [1, ...ends[1]]),
    el("a:lin", { ang, scaled: 0 }),
  );
}

function gradientNode(style: Style, opacity: number, [w, h]: [number, number], isEllipse: boolean): XmlNode {
  const direction = (style.gradient_direction ?? "").toLowerCase();
  // In draw.io, the last color starts at an ellipse that touches the sides. PowerPoint only has circles, up to
  // the corners. This one has the same area as the ellipse
  const end = direction === "radial" && !isEllipse ? Math.sqrt(w * h) / Math.hypot(w, h) : 1;
  return el(
    "a:gradFill", { rotWithShape: 1 }, stopsNode([0, style.fill!, opacity], [end, style.gradient_color!, opacity]),
    direction === "radial"
      ? el("a:path", { path: isEllipse ? "shape" : "circle" }, el("a:fillToRect", { l: 50000, t: 50000, r: 50000, b: 50000 }))
      : el("a:lin", { ang: (lookup(GRADIENT_ANGLES, direction) ?? 90) * 60000, scaled: 0 }),
  );
}

/**
 * The fill of a shape: a plain color, a gradient or a hatching.
 *
 * Radial gradients depend on the size of the shape, and on which of PowerPoint's own shapes it is.
 */
export function shapeFillNode(style: Style, opacity = 1, size: [number, number] = [1, 1], preset = ""): XmlNode {
  opacity *= style.fill_opacity;
  if (style.fill && style.gradient_color) return gradientNode(style, opacity, size, preset === "ellipse");
  if (!style.fill || !style.fill_pattern) return fillNode(style.fill, opacity);
  return el(
    "a:pattFill", { prst: lookup(FILL_PATTERNS, style.fill_pattern) ?? "wdUpDiag" },
    el("a:fgClr", {}, colorNode(style.fill, opacity)), el("a:bgClr", {}, colorNode("FFFFFF", opacity)),
  );
}

/** The line of a shape or connector. */
export function lineNode(style: Style, ends: XmlNode[] = []): XmlNode {
  const { stroke, stroke_width: width } = style;
  const { cap, nodes } = lineDetails(style, width, mapDashPattern(style.dash));
  return el(
    "a:ln", { w: stroke !== null && width > 0 ? lineWidthToEmu(width) : null, cap: stroke === null ? null : cap },
    fillNode(stroke, style.stroke_opacity), ...(stroke === null ? [] : nodes), ...ends,
  );
}

/** The dashes of draw.io, in line widths. */
const DASHES = [3, 3];

/** The ends, dashes and corners of a line. Without a pattern of its own, it gets the given dashes. */
export function lineDetails(
  style: Style, width: number, dash: string | null,
): { cap: string | null; nodes: XmlNode[] } {
  const { line_cap: cap } = style;
  const join = style.line_join ?? (width > 1 ? "miter" : null); // On thin lines, corners look the same
  let pattern = style.dash_pattern;
  if (cap) {
    // The ends make dashes longer, but PowerPoint counts them as a part of the dashes
    pattern = (pattern.length ? pattern : DASHES).map((size, index) => Math.max(size + (index % 2 ? -1 : 1), 0));
  }
  const nodes: XmlNode[] = [];
  if (dash && dash !== "solid" && pattern.length) {
    const lengths = pattern.map((length) => Math.trunc(length * 100000));
    const dashes = lengths.flatMap((d, index) => (index % 2 ? [] : [el("a:ds", { d, sp: lengths[index + 1] })]));
    nodes.push(el("a:custDash", {}, ...dashes));
  } else if (dash && dash !== "solid") {
    nodes.push(el("a:prstDash", { val: dash }));
  }
  if (join) nodes.push(el(`a:${join}`, { lim: join === "miter" ? 800000 : null }));
  return { cap: cap && { round: "rnd", square: "sq" }[cap], nodes };
}

/** How much larger the blur of PowerPoint has to be to spread as far as the one of draw.io. */
const BLUR_SCALE = 2.8;

/** The shadow. Without one, the empty list keeps away the shadow of the theme. */
export function shadowNode(shadow: Shadow | null): XmlNode {
  if (!shadow) return el("a:effectLst");
  const { dx, dy, blur, color, opacity } = shadow;
  const angle = modulo(round(((Math.atan2(dy, dx) * 180) / Math.PI) * 60000), 360 * 60000);
  return el("a:effectLst", {}, el(
    "a:outerShdw",
    { blurRad: pxToEmu(blur * BLUR_SCALE), dist: pxToEmu(Math.hypot(dx, dy)), dir: angle, algn: "ctr", rotWithShape: 0 },
    colorNode(color, opacity),
  ));
}
