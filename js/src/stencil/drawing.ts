/**
 * Converts draw.io stencils into vector parts (px coordinates relative to the shape).
 *
 * Follows the drawing rules of draw.io's mxStencil.js. The AWS and Kubernetes shapes that
 * draw.io composes in code are handled by COMPOSITES.
 */
import { parseColor } from "../loader/color";
import { lookup } from "../data/lookup";
import { styleNumber, type StyleValues } from "../data/shapes";
import { attribute, findChildren } from "../dom";
import type { Point } from "../geom/polyline";
import { create, SHAPE_FILL, SHAPE_STROKE, VectorPart, type Command } from "../model/model";
import { parseNumber } from "../numbers";
import { edgesOf, flatten, splitForEvenOdd } from "./winding";

type FindStencil = (name: string | null | undefined) => Promise<Element | null>;
type Color = string | null;

const KAPPA = 0.5522847498;
const MASK_SIZE = 256;

function numberOf(element: Element, name: string, fallback = 0): number {
  return parseNumber(element.getAttribute(name)) ?? fallback;
}

const SHAPE_COLORS: Record<string, Color> = {
  fill: SHAPE_FILL, fillColor: SHAPE_FILL, stroke: SHAPE_STROKE, strokeColor: SHAPE_STROKE,
};

function resolveColor(element: Element, style: StyleValues): Color {
  const value = attribute(element, "color").trim();
  const own = lookup(SHAPE_COLORS, value);
  if (own) return own;
  if (value.toLowerCase() === "none") return null;
  const color = parseColor(value);
  if (color) return color;
  // Any other value names a style key, with an optional default color.
  const fallback = element.tagName === "fillcolor" ? "FFFFFF" : "000000";
  let styled = style[value] || element.getAttribute("default");
  if (styled === "default") styled = element.getAttribute("default") || fallback;
  if (styled === null || styled.toLowerCase() === "none") return null;
  return lookup(SHAPE_COLORS, styled) ?? parseColor(styled) ?? fallback;
}

/** Convert an SVG arc to Bezier curves (SVG 1.1, appendix F.6). */
function arcToCurves(
  [x0, y0]: Point, rx: number, ry: number, rotation: number, largeArc: boolean, sweep: boolean, [x, y]: Point,
): Command[] {
  [rx, ry] = [Math.abs(rx), Math.abs(ry)];
  if (x0 === x && y0 === y) return [];
  if (rx === 0 || ry === 0) return [["L", x, y]];
  const phi = (rotation * Math.PI) / 180;
  const [cosPhi, sinPhi] = [Math.cos(phi), Math.sin(phi)];
  const [dx, dy] = [(x0 - x) / 2, (y0 - y) / 2];
  const x1 = cosPhi * dx + sinPhi * dy;
  const y1 = -sinPhi * dx + cosPhi * dy;
  const scale = (x1 / rx) ** 2 + (y1 / ry) ** 2;
  if (scale > 1) {
    rx *= Math.sqrt(scale);
    ry *= Math.sqrt(scale);
  }
  const denominator = (rx * y1) ** 2 + (ry * x1) ** 2;
  let factor = Math.sqrt(Math.max(0, ((rx * ry) ** 2 - denominator) / denominator));
  if (largeArc === sweep) factor = -factor;
  const [cxp, cyp] = [(factor * rx * y1) / ry, (-factor * ry * x1) / rx];
  const cx = cosPhi * cxp - sinPhi * cyp + (x0 + x) / 2;
  const cy = sinPhi * cxp + cosPhi * cyp + (y0 + y) / 2;
  const start = Math.atan2((y1 - cyp) / ry, (x1 - cxp) / rx);
  let delta = Math.atan2((-y1 - cyp) / ry, (-x1 - cxp) / rx) - start;
  if (sweep && delta < 0) delta += 2 * Math.PI;
  else if (!sweep && delta > 0) delta -= 2 * Math.PI;
  const count = Math.max(1, Math.ceil(Math.abs(delta) / (Math.PI / 2) - 1e-9));
  const step = delta / count;
  const handle = (4 / 3) * Math.tan(step / 4);
  const point = (ux: number, uy: number): Point => [
    cx + rx * ux * cosPhi - ry * uy * sinPhi, cy + rx * ux * sinPhi + ry * uy * cosPhi,
  ];
  return Array.from({ length: count }, (_, i): Command => {
    const [a, b] = [start + i * step, start + (i + 1) * step];
    const c1 = point(Math.cos(a) - handle * Math.sin(a), Math.sin(a) + handle * Math.cos(a));
    const c2 = point(Math.cos(b) + handle * Math.sin(b), Math.sin(b) - handle * Math.cos(b));
    const end = i === count - 1 ? [x, y] as Point : point(Math.cos(b), Math.sin(b));
    return ["C", ...c1, ...c2, ...end];
  });
}

type Bounds = [x: number, y: number, w: number, h: number];

function rectCommands(x: number, y: number, w: number, h: number): Command[] {
  return [["M", x, y], ["L", x + w, y], ["L", x + w, y + h], ["L", x, y + h], ["Z"]];
}

function roundRectCommands(x: number, y: number, w: number, h: number, r: number): Command[] {
  const k = r * (1 - KAPPA);
  const [right, bottom] = [x + w, y + h];
  return [
    ["M", x + r, y], ["L", right - r, y], ["C", right - k, y, right, y + k, right, y + r],
    ["L", right, bottom - r], ["C", right, bottom - k, right - k, bottom, right - r, bottom],
    ["L", x + r, bottom], ["C", x + k, bottom, x, bottom - k, x, bottom - r],
    ["L", x, y + r], ["C", x, y + k, x + k, y, x + r, y], ["Z"],
  ];
}

function ellipseCommands(x: number, y: number, w: number, h: number): Command[] {
  const [rx, ry] = [w / 2, h / 2];
  const [cx, cy] = [x + rx, y + ry];
  const [kx, ky] = [rx * KAPPA, ry * KAPPA];
  return [
    ["M", x, cy], ["C", x, cy - ky, cx - kx, y, cx, y],
    ["C", cx + kx, y, x + w, cy - ky, x + w, cy],
    ["C", x + w, cy + ky, cx + kx, y + h, cx, y + h],
    ["C", cx - kx, y + h, x, cy + ky, x, cy], ["Z"],
  ];
}

interface PaintState {
  fill: Color;
  stroke: Color;
  strokeWidth: number;
  dashed: boolean;
  alpha: number;
  fillAlpha: number;
  strokeAlpha: number;
}

/** Stencils that are part of another one. */
export type Icons = ReadonlyMap<string, Element>;

/** Runs the drawing instructions of one stencil. */
class StencilPainter {
  readonly parts: VectorPart[] = [];
  private commands: Command[] = [];
  private position: Point = [0, 0];
  private readonly angle: number;
  private readonly center: Point;
  private readonly origin: Point;
  private readonly sx: number;
  private readonly sy: number;
  private state: PaintState;
  private readonly saved: PaintState[] = [];

  constructor(
    stencil: Element, private readonly style: StyleValues, [x, y, w, h]: Bounds, fill: Color, stroke: Color,
    private readonly icons: Icons,
  ) {
    this.angle = lookup({ south: 90, west: 180, north: 270 }, style.direction ?? "") ?? 0;
    this.center = [x + w / 2, y + h / 2];
    // A stencil turned by 90 degrees is laid out in swapped bounds and then rotated.
    if (this.angle % 180 === 90) [x, y, w, h] = [x + (w - h) / 2, y + (h - w) / 2, h, w];
    const [w0, h0] = [numberOf(stencil, "w", 100) || 100, numberOf(stencil, "h", 100) || 100];
    [this.sx, this.sy] = [w / w0, h / h0];
    if (stencil.getAttribute("aspect") === "fixed") {
      this.sx = this.sy = Math.min(this.sx, this.sy);
      x += (w - w0 * this.sx) / 2;
      y += (h - h0 * this.sy) / 2;
    }
    this.origin = [x, y];
    const strokeWidth = stencil.getAttribute("strokewidth") === "inherit"
      ? styleNumber(style, "strokeWidth", 1)
      : numberOf(stencil, "strokewidth", 1) * this.scale;
    this.state = { fill, stroke, strokeWidth, dashed: style.dashed === "1", alpha: 1, fillAlpha: 1, strokeAlpha: 1 };
  }

  private get scale(): number {
    return Math.min(this.sx, this.sy);
  }

  paint(section: Element | undefined): void {
    for (const element of section?.children ?? []) this.run(element);
  }

  private run(element: Element): void {
    const { state } = this;
    switch (element.tagName) {
      case "path": this.commands = this.readPath(element); break;
      case "rect": this.commands = rectCommands(...this.boundsOf(element)); break;
      case "roundrect": {
        const [x, y, w, h] = this.boundsOf(element);
        const radius = (Math.min(w, h) * (numberOf(element, "arcsize") || 15)) / 100;
        this.commands = roundRectCommands(x, y, w, h, Math.min(radius, w / 2, h / 2));
        break;
      }
      case "ellipse": this.commands = ellipseCommands(...this.boundsOf(element)); break;
      case "include-shape": this.include(element); break;
      case "fill": this.finish(true, false); break;
      case "stroke": this.finish(false, true); break;
      case "fillstroke": this.finish(true, true); break;
      case "save": this.saved.push({ ...state }); break;
      case "restore": this.state = this.saved.pop() ?? state; break;
      case "fillcolor": state.fill = resolveColor(element, this.style); break;
      case "strokecolor": state.stroke = resolveColor(element, this.style); break;
      case "strokewidth":
        state.strokeWidth = numberOf(element, "width", 1) * (element.getAttribute("fixed") === "1" ? 1 : this.scale);
        break;
      case "dashed": state.dashed = numberOf(element, "dashed") === 1; break;
      case "alpha": state.alpha = numberOf(element, "alpha", 1); break;
      case "fillalpha": state.fillAlpha = numberOf(element, "alpha", 1); break;
      case "strokealpha": state.strokeAlpha = numberOf(element, "alpha", 1); break;
    }
  }

  /** Draw another stencil with the current colors. */
  private include(element: Element): void {
    const stencil = this.icons.get(attribute(element, "name"));
    if (!stencil) return;
    const { direction: _, ...style } = this.style;
    const painter = new StencilPainter(stencil, style, this.boundsOf(element), null, null, this.icons);
    const isInherited = stencil.getAttribute("strokewidth") === "inherit";
    painter.state = { ...this.state, strokeWidth: isInherited ? this.state.strokeWidth : painter.state.strokeWidth };
    painter.paint(findChildren(stencil, "background")[0]);
    painter.paint(findChildren(stencil, "foreground")[0]);
    for (const part of painter.parts) {
      part.commands = this.rotate(part.commands);
      if (element.hasAttribute("strokewidth")) part.stroke_width = numberOf(element, "strokewidth", 1);
      this.parts.push(part);
    }
  }

  private pointOf(element: Element, suffix = ""): Point {
    return [
      this.origin[0] + numberOf(element, `x${suffix}`) * this.sx,
      this.origin[1] + numberOf(element, `y${suffix}`) * this.sy,
    ];
  }

  private boundsOf(element: Element): Bounds {
    return [...this.pointOf(element), numberOf(element, "w") * this.sx, numberOf(element, "h") * this.sy];
  }

  /**
   * draw.io may go on drawing after "close" without a new "move". PowerPoint hides the
   * whole shape in that case, so every outline has to begin with its own "M".
   */
  private readPath(path: Element): Command[] {
    const result: Command[] = [];
    let start = this.position;
    let isOpen = false;
    for (const element of path.children) {
      if (element.tagName === "close") {
        if (isOpen) {
          result.push(["Z"]);
          this.position = start;
          isOpen = false;
        }
        continue;
      }
      if (element.tagName === "move") {
        start = this.position = this.pointOf(element);
        isOpen = false;
        continue;
      }
      const commands = this.readSegment(element);
      if (!commands.length) continue;
      if (!isOpen) {
        start = this.position;
        result.push(["M", ...start]);
        isOpen = true;
      }
      result.push(...commands);
      this.position = commands[commands.length - 1].slice(-2) as Point;
    }
    return result;
  }

  private readSegment(element: Element): Command[] {
    switch (element.tagName) {
      case "line": return [["L", ...this.pointOf(element)]];
      case "curve": return [["C", ...this.pointOf(element, "1"), ...this.pointOf(element, "2"), ...this.pointOf(element, "3")]];
      case "quad": {
        const [[px, py], [qx, qy], [ex, ey]] = [this.position, this.pointOf(element, "1"), this.pointOf(element, "2")];
        return [[
          "C", px + ((qx - px) * 2) / 3, py + ((qy - py) * 2) / 3, ex + ((qx - ex) * 2) / 3, ey + ((qy - ey) * 2) / 3, ex, ey,
        ]];
      }
      case "arc":
        return arcToCurves(
          this.position, numberOf(element, "rx") * this.sx, numberOf(element, "ry") * this.sy,
          numberOf(element, "x-axis-rotation"), numberOf(element, "large-arc-flag") !== 0,
          numberOf(element, "sweep-flag") !== 0, this.pointOf(element),
        );
      default: return [];
    }
  }

  private finish(useFill: boolean, useStroke: boolean): void {
    const { state } = this;
    const fill = useFill ? state.fill : null;
    const stroke = useStroke ? state.stroke : null;
    if (this.commands.length && (fill || stroke)) {
      const outline = create(VectorPart, {
        commands: this.rotate(this.commands), fill, stroke, stroke_width: state.strokeWidth, dashed: state.dashed,
        fill_alpha: state.alpha * state.fillAlpha, stroke_alpha: state.alpha * state.strokeAlpha,
      });
      const areas = fill ? splitForEvenOdd(outline.commands) : [];
      if (areas.length > 1) {
        this.parts.push(...areas.map((commands) => create(VectorPart, { ...outline, commands, stroke: null })));
        outline.fill = null;
      }
      if (outline.fill || outline.stroke) this.parts.push(outline);
    }
    this.commands = [];
  }

  private rotate(commands: Command[]): Command[] {
    if (!this.angle) return commands;
    const [cos, sin] = this.angle === 90 ? [0, 1] : this.angle === 180 ? [-1, 0] : [0, -1];
    const [cx, cy] = this.center;
    return commands.map(([op, ...values]) => {
      const points: number[] = [];
      for (let index = 0; index < values.length; index += 2) {
        const [dx, dy] = [values[index]! - cx, values[index + 1]! - cy];
        points.push(cx + dx * cos - dy * sin, cy + dx * sin + dy * cos);
      }
      return [op, ...points] as Command;
    });
  }
}

/** Draw a stencil into the given bounds. */
export function drawStencil(
  stencil: Element, style: StyleValues, bounds: Bounds, fill: Color = SHAPE_FILL, stroke: Color = SHAPE_STROKE,
  icons: Icons = new Map(),
): VectorPart[] {
  const painter = new StencilPainter(stencil, style, bounds, fill, stroke, icons);
  painter.paint(findChildren(stencil, "background")[0]);
  painter.paint(findChildren(stencil, "foreground")[0]);
  return merge(painter.parts, bounds);
}

/** The area filled by a path, with holes, on a grid: a number for each row, with a bit for each column. */
function fillMask(commands: Command[], x: number, y: number, scale: number): bigint[] {
  const mask = new Array<bigint>(MASK_SIZE).fill(0n);
  for (const outline of flatten(commands)) {
    const points = outline.map(([px, py]): Point => [(px - x) * scale - 0.5, (py - y) * scale - 0.5]);
    for (const [[x1, y1], [x2, y2]] of edgesOf(points)) {
      const end = Math.min(Math.ceil(Math.max(y1, y2)), MASK_SIZE);
      for (let row = Math.max(Math.ceil(Math.min(y1, y2)), 0); row < end; row++) {
        // Flip everything left of each crossing. What is flipped an odd number of times is inside
        const crossing = Math.ceil(x1 + ((row - y1) * (x2 - x1)) / (y2 - y1));
        mask[row] ^= (1n << BigInt(Math.min(Math.max(crossing, 0), MASK_SIZE))) - 1n;
      }
    }
  }
  return mask;
}

function hasSamePaint(a: VectorPart, b: VectorPart): boolean {
  return (["fill", "stroke", "stroke_width", "dashed", "fill_alpha", "stroke_alpha"] as const).every(
    (key) => a[key] === b[key],
  );
}

/**
 * Join neighboring parts that are painted alike, so an icon needs fewer shapes.
 *
 * Overlapping areas would cancel out within one path, so overlapping parts stay separate.
 */
function merge(parts: VectorPart[], [x, y, w, h]: Bounds): VectorPart[] {
  const merged: VectorPart[] = [];
  let covered: bigint[] = [];
  const scale = MASK_SIZE / (Math.max(w, h) || 1);
  for (const [index, part] of parts.entries()) {
    const last = merged[merged.length - 1];
    const alike = last !== undefined && hasSamePaint(last, part);
    if (!alike && !(index + 1 < parts.length && hasSamePaint(part, parts[index + 1]))) {
      merged.push(part);
      continue;
    }
    const mask = part.fill ? fillMask(part.commands, x, y, scale) : [];
    if (alike && !mask.some((bits, row) => bits & (covered[row] ?? 0n))) {
      last.commands = [...last.commands, ...part.commands];
      covered = mask.map((bits, row) => bits | (covered[row] ?? 0n));
    } else {
      merged.push(part);
      covered = mask;
    }
  }
  return merged;
}

type Compose = (find: FindStencil, style: StyleValues, w: number, h: number) => Promise<VectorPart[]>;

async function drawGlyph(
  find: FindStencil, name: string | null | undefined, style: StyleValues, bounds: Bounds, color: string = SHAPE_STROKE,
): Promise<VectorPart[]> {
  const stencil = await find(name);
  return stencil ? drawStencil(stencil, style, bounds, color, null) : [];
}

function tile(bounds: Bounds, fill: Color, stroke: Color = null): VectorPart {
  return create(VectorPart, { commands: rectCommands(...bounds), fill, stroke });
}

const drawResourceIcon: Compose = async (find, style, w, h) => [
  tile([0, 0, w, h], SHAPE_FILL),
  ...(await drawGlyph(find, style.resIcon, style, [w * 0.1, h * 0.1, w * 0.8, h * 0.8])),
];

const drawProductIcon: Compose = async (find, style, w, h) => {
  const [offset, size] = [1 + w * 0.15, w * 0.7 - 2];
  return [
    tile([0, 0, w, h], SHAPE_STROKE), tile([1, 1, w - 2, w - 2], SHAPE_FILL),
    ...(await drawGlyph(find, style.prIcon, style, [offset, offset, size, size])),
  ];
};

function drawGroupFrame(style: StyleValues, w: number, h: number, stroke: Color): VectorPart {
  const frame = tile([0, 0, w, h], SHAPE_FILL, stroke);
  frame.stroke_width = styleNumber(style, "strokeWidth", 1);
  frame.dashed = style.dashed === "1";
  return frame;
}

const drawGroup = (centered: boolean): Compose => async (find, style, w, h) => {
  const size = styleNumber(style, "grIconSize", 25);
  return [
    drawGroupFrame(style, w, h, (style.grStroke ?? "1") === "1" ? SHAPE_STROKE : null),
    ...(await drawGlyph(find, style.grIcon, style, [centered ? (w - size) / 2 : 0, 0, size, size])),
  ];
};

const drawGroup2: Compose = async (find, style, w, h) => {
  const size = styleNumber(style, "grIconSize", 25);
  return [
    drawGroupFrame(style, w, h, SHAPE_STROKE), tile([0, 0, size, size], SHAPE_STROKE),
    ...(await drawGlyph(find, style.grIcon, style, [size * 0.1, size * 0.1, size * 0.8, size * 0.8], "FFFFFF")),
  ];
};

/** Where the glyph of Kubernetes icons is: x (from the center), y, width and height, as parts of the size. */
const KUBERNETES_GLYPH: Bounds = [-0.3, 0.2, 0.6, 0.6];
const KUBERNETES_GLYPHS: Record<string, Bounds> = {
  cm: [-0.3, 0.25, 0.6, 0.5], c_role: [-0.25, 0.2, 0.5, 0.6], crb: [-0.25, 0.3, 0.5, 0.3],
  crd: [-0.25, 0.2, 0.6, 0.6], deploy: [-0.27, 0.25, 0.6, 0.55], hpa: [-0.4, 0.1, 0.8, 0.8],
};

async function drawKubernetesFrame(find: FindStencil, style: StyleValues, w: number, h: number): Promise<VectorPart[]> {
  const name = "mxgraph.kubernetes.frame";
  return [
    ...(await drawGlyph(find, name, style, [0, 0, w, h])),
    ...(await drawGlyph(find, name, style, [w * 0.03, h * 0.03, w * 0.94, h * 0.94], SHAPE_FILL)),
  ];
}

const drawKubernetesIcon: Compose = async (find, style, w, h) => [
  ...(await drawKubernetesFrame(find, style, w, h)),
  ...(await drawGlyph(find, iconName("mxgraph.kubernetes.icon", style), style, [w * 0.2, h * 0.2, w * 0.6, h * 0.6])),
];

const drawKubernetesIcon2: Compose = async (find, style, w, h) => {
  const [left, top, width, height] = lookup(KUBERNETES_GLYPHS, style.prIcon ?? "") ?? KUBERNETES_GLYPH;
  let [sizeW, sizeH] = [Math.min(w, h), Math.min(w, h)];
  if (style.kubernetesLabel === "1") [sizeW, sizeH] = [sizeW * 0.8, sizeH * 0.72]; // Leave room for the caption
  const bounds: Bounds = [w / 2 + left * sizeW, top * h, width * sizeW, height * sizeH];
  return [
    ...(await drawKubernetesFrame(find, style, w, h)),
    ...(await drawGlyph(find, iconName("mxgraph.kubernetes.icon2", style), style, bounds)),
  ];
};

/** The stencil that a composed shape shows on its background. */
export function iconName(shapeType: string, style: StyleValues): string | null {
  const icon = style.resIcon || style.prIcon || style.grIcon || null;
  if (icon && shapeType === "mxgraph.kubernetes.icon") return `mxgraph.kubernetes.${icon}`;
  if (icon && shapeType === "mxgraph.kubernetes.icon2") return `mxgraph.kubernetes2.${icon}`;
  return icon;
}

/** Shapes that draw.io composes from a background and another stencil. */
export const COMPOSITES: Record<string, Compose> = {
  "mxgraph.aws4.resourceicon": drawResourceIcon,
  "mxgraph.aws4.producticon": drawProductIcon,
  "mxgraph.aws4.group": drawGroup(false),
  "mxgraph.aws4.groupcenter": drawGroup(true),
  "mxgraph.aws4.group2": drawGroup2,
  "mxgraph.kubernetes.icon": drawKubernetesIcon,
  "mxgraph.kubernetes.icon2": drawKubernetesIcon2,
};
