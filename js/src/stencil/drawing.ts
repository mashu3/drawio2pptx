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
import { create, Gradient, SHAPE_FILL, SHAPE_STROKE, VectorPart, type Label } from "../model/model";
import { parseNumber } from "../numbers";
import { Canvas, merge, rectCommands, type Bounds, type Color } from "./canvas";

type FindStencil = (name: string | null | undefined) => Promise<Element | null>;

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

/** Stencils that are part of another one. */
export type Icons = ReadonlyMap<string, Element>;

/** Runs the drawing instructions of one stencil. */
class StencilPainter extends Canvas {
  private readonly origin: Point;
  private readonly sx: number;
  private readonly sy: number;

  constructor(
    stencil: Element, style: StyleValues, bounds: Bounds, fill: Color, stroke: Color, private readonly icons: Icons,
  ) {
    super(style, bounds);
    let [x, y, w, h] = this.bounds;
    const [w0, h0] = [numberOf(stencil, "w", 100) || 100, numberOf(stencil, "h", 100) || 100];
    [this.sx, this.sy] = [w / w0, h / h0];
    if (stencil.getAttribute("aspect") === "fixed") {
      this.sx = this.sy = Math.min(this.sx, this.sy);
      x += (w - w0 * this.sx) / 2;
      y += (h - h0 * this.sy) / 2;
    }
    this.origin = [x, y];
    Object.assign(this.state, { fill, stroke });
    if (!inheritsStrokeWidth(stencil)) this.state.strokeWidth = numberOf(stencil, "strokewidth", 1) * this.scale;
  }

  private get scale(): number {
    return Math.min(this.sx, this.sy);
  }

  /** Draw the background and the foreground of a stencil. */
  draw(stencil: Element): void {
    for (const name of ["background", "foreground"]) this.runAll(findChildren(stencil, name)[0]);
  }

  private runAll(parent: Element | undefined): void {
    for (const element of parent?.children ?? []) this.run(element);
  }

  private run(element: Element): void {
    const { state } = this;
    switch (element.tagName) {
      case "path":
        this.begin();
        this.runAll(element);
        break;
      case "move": this.move(...this.pointOf(element)); break;
      case "line": this.line(...this.pointOf(element)); break;
      case "curve":
        this.curve(...this.pointOf(element, "1"), ...this.pointOf(element, "2"), ...this.pointOf(element, "3"));
        break;
      case "quad": this.quad(...this.pointOf(element, "1"), ...this.pointOf(element, "2")); break;
      case "arc":
        this.arc(
          numberOf(element, "rx") * this.sx, numberOf(element, "ry") * this.sy, numberOf(element, "x-axis-rotation"),
          numberOf(element, "large-arc-flag") !== 0, numberOf(element, "sweep-flag") !== 0, ...this.pointOf(element),
        );
        break;
      case "close": this.close(); break;
      case "rect": this.rect(...this.boundsOf(element)); break;
      case "roundrect": {
        const [x, y, w, h] = this.boundsOf(element);
        const radius = Math.min((Math.min(w, h) * (numberOf(element, "arcsize") || 15)) / 100, w / 2, h / 2);
        this.roundRect(x, y, w, h, radius, radius);
        break;
      }
      case "ellipse": this.ellipse(...this.boundsOf(element)); break;
      case "text": {
        let rotation = -numberOf(element, "rotation") - (element.getAttribute("vertical") === "1" ? 90 : 0);
        // The text stays level if the shape is rotated
        if (element.getAttribute("align-shape") === "0") rotation -= styleNumber(this.style, "rotation", 0);
        this.text(
          attribute(element, "str"), ...this.pointOf(element), element.getAttribute("align") || "left",
          element.getAttribute("valign") || "top", rotation,
        );
        break;
      }
      case "include-shape": this.includeShape(element); break;
      case "fill": this.paint(true, false); break;
      case "stroke": this.paint(false, true); break;
      case "fillstroke": this.paint(true, true); break;
      case "save": this.save(); break;
      case "restore": this.restore(); break;
      case "fillcolor":
        state.fill = resolveColor(element, this.style);
        state.gradient = null;
        break;
      case "gradient": { // Only the shapes of this package have this
        const [color, alpha] = [resolveColor(element, this.style), numberOf(element, "alpha", 1)];
        const direction = element.getAttribute("direction") || "south";
        if (color) state.gradient = create(Gradient, { color, direction, start_opacity: alpha, end_opacity: alpha });
        break;
      }
      case "strokecolor": state.stroke = resolveColor(element, this.style); break;
      case "strokewidth":
        state.strokeWidth = numberOf(element, "width", 1) * (element.getAttribute("fixed") === "1" ? 1 : this.scale);
        break;
      case "dashed": state.dashed = numberOf(element, "dashed") === 1; break;
      case "alpha": this.setAlpha(numberOf(element, "alpha", 1)); break;
      case "fillalpha": state.fillAlpha = numberOf(element, "alpha", 1); break;
      case "strokealpha": state.strokeAlpha = numberOf(element, "alpha", 1); break;
      case "fontsize": state.fontSize = numberOf(element, "size", 11) * this.scale; break;
      case "fontstyle": state.fontStyle = Math.trunc(numberOf(element, "style")); break;
      case "fontfamily": state.fontFamily = element.getAttribute("family"); break;
      case "fontcolor": state.fontColor = resolveColor(element, this.style); break;
    }
  }

  /** Draw another stencil with the current colors. */
  private includeShape(element: Element): void {
    const stencil = this.icons.get(attribute(element, "name"));
    const strokeWidth = element.getAttribute("strokewidth") ? numberOf(element, "strokewidth", 1) : null;
    const bounds = this.boundsOf(element);
    if (stencil) includeStencil(this, stencil, this.isSideways ? swapSides(bounds) : bounds, this.icons, strokeWidth);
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
}

function inheritsStrokeWidth(stencil: Element): boolean {
  return stencil.getAttribute("strokewidth") === "inherit";
}

/**
 * The same place with the other proportions.
 *
 * draw.io lays out a stencil that is part of a shape for the direction of the shape, although this is turned already.
 */
export function swapSides([x, y, w, h]: Bounds): Bounds {
  return [x + (w - h) / 2, y + (h - w) / 2, h, w];
}

/** Draw a stencil as a part of something else, with the current colors. */
export function includeStencil(
  canvas: Canvas, stencil: Element, bounds: Bounds, icons: Icons, strokeWidth: number | null = null, direction = "",
): void {
  const painter = new StencilPainter(stencil, { ...canvas.style, direction }, bounds, null, null, icons);
  painter.isSideways = canvas.isSideways;
  const { strokeWidth: ownWidth } = painter.state;
  painter.state = { ...canvas.state, gradient: null };
  if (!inheritsStrokeWidth(stencil)) painter.state.strokeWidth = ownWidth;
  painter.draw(stencil);
  canvas.include(painter, strokeWidth);
}

export interface Drawing {
  parts: VectorPart[];
  texts: Label[];
}

/** Draw a stencil into the given bounds. */
export function drawStencil(
  stencil: Element, style: StyleValues, bounds: Bounds, fill: Color = SHAPE_FILL, stroke: Color = SHAPE_STROKE,
  icons: Icons = new Map(),
): Drawing {
  const painter = new StencilPainter(stencil, style, bounds, fill, stroke, icons);
  painter.draw(stencil);
  return { parts: merge(painter.parts, bounds), texts: painter.texts };
}

type Compose = (find: FindStencil, style: StyleValues, w: number, h: number) => Promise<VectorPart[]>;

async function drawGlyph(
  find: FindStencil, name: string | null | undefined, style: StyleValues, bounds: Bounds, color: string = SHAPE_STROKE,
): Promise<VectorPart[]> {
  const stencil = await find(name);
  if (style.direction === "north" || style.direction === "south") bounds = swapSides(bounds);
  return stencil ? drawStencil(stencil, { ...style, direction: "" }, bounds, color, null).parts : [];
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

/** Shapes that draw.io composes from a background and another stencil. Their direction does not turn them yet. */
export const COMPOSITES: Record<string, Compose> = {
  "mxgraph.aws4.resourceicon": drawResourceIcon,
  "mxgraph.aws4.producticon": drawProductIcon,
  "mxgraph.aws4.group": drawGroup(false),
  "mxgraph.aws4.groupcenter": drawGroup(true),
  "mxgraph.aws4.group2": drawGroup2,
  "mxgraph.kubernetes.icon": drawKubernetesIcon,
  "mxgraph.kubernetes.icon2": drawKubernetesIcon2,
};
