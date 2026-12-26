/**
 * Decides how each draw.io shape is drawn in PowerPoint.
 *
 * Order: a matching PowerPoint shape, the draw.io stencil, and finally a rectangle.
 * Loader and writer contain no icon-library specific decisions.
 */
import { lookup } from "../data/lookup";
import { findPreset, RECTANGULAR_SHAPES, slantSize, styleNumber, type StyleValues } from "../data/shapes";
import { attribute, findAll, findFirst } from "../dom";
import type { ConversionLogger } from "../logger";
import type { VectorPart } from "../model/model";
import { basicShape, hasRoundCorners, isDrawn } from "../stencil/basic";
import { BPMN_SHAPES, hasBpmnSymbol } from "../stencil/bpmn";
import { COMPOSITES, drawStencil, iconName, type Icons } from "../stencil/drawing";
import { readInlineStencil, type StencilLibrary } from "../stencil/library";
import { cylinderLid } from "./labels";

/** PowerPoint shapes with a fixed form, which only fits the default size of draw.io. */
const DEFAULT_SIZES: Record<string, number> = { document: 0.3, tape: 0.4 };

/** How to draw a shape: as its parts or, if there are none, as a PowerPoint shape. */
export interface ResolvedShape {
  preset: string;
  adjustments: number[];
  parts: VectorPart[];
  /** Nothing is drawn, such as for a table cell without borders. */
  empty: boolean;
}

/** Adjustments that give a PowerPoint shape the proportions it has in draw.io. */
function getAdjustments(preset: string, shapeType: string, style: StyleValues, w: number, h: number): number[] {
  const side = Math.min(w, h);
  const slant = slantSize(shapeType, style, w);
  if (slant !== null) return [slant / side];
  if (preset === "cube") return [0.51666]; // The top face is closer to a square
  if (preset === "can") return [(2 * cylinderLid(shapeType, style, h)) / side];
  if (preset === "rightArrow") {
    const head = Math.max(0, Math.min(w, styleNumber(style, "dx", 20)));
    return [1 - Math.max(0, Math.min(1, styleNumber(style, "dy", 0.6))), head / side];
  }
  return [];
}

/** Whether the PowerPoint shape can look like the one of draw.io with this style. */
function fitsPreset(shapeType: string, style: StyleValues): boolean {
  if (!isDrawn(shapeType)) return true;
  if (["north", "south", "west"].includes(style.direction ?? "") && shapeType !== "rhombus") return false;
  if (style.rounded === "1" && hasRoundCorners(shapeType)) return false;
  const usual = lookup(DEFAULT_SIZES, shapeType);
  if (usual !== undefined) return styleNumber(style, "size", usual) === usual;
  return style.lid !== "0" && (shapeType !== "right_arrow" || styleNumber(style, "notch", 0) === 0);
}

/** Finds the look of shapes. */
export class ShapeResolver {
  private readonly warned = new Set<string>();

  constructor(private readonly library: StencilLibrary, private readonly logger: ConversionLogger) {}

  async resolve(shapeType: string, style: StyleValues, w: number, h: number): Promise<ResolvedShape> {
    if (shapeType === "tablerow" && ["top", "left", "bottom", "right"].some((side) => style[side] === "0")) {
      shapeType = "partialrectangle";
    }
    const preset = findPreset(shapeType);
    if (preset && fitsPreset(shapeType, style)) {
      return { preset, adjustments: getAdjustments(preset, shapeType, style, w, h), parts: [], empty: false };
    }
    const parts = await this.draw(shapeType, style, w, h);
    if (shapeType.startsWith("stencil(")) shapeType = "stencil(…)";
    if (!parts.length && !isDrawn(shapeType) && !RECTANGULAR_SHAPES.has(shapeType)) {
      this.warn(shapeType, `Unsupported shape '${shapeType}' was drawn as a rectangle`);
    }
    return { preset: "rect", adjustments: [], parts, empty: !parts.length && isDrawn(shapeType) };
  }

  /** Warn about a shape once per name, because diagrams often repeat the same icon. */
  private warn(name: string, message: string): void {
    if (this.warned.has(name)) return;
    this.warned.add(name);
    this.logger.warn(message);
  }

  private async draw(name: string, style: StyleValues, w: number, h: number): Promise<VectorPart[]> {
    const compose = lookup(COMPOSITES, name);
    if (compose) {
      const icon = iconName(name, style);
      if (icon && !(await this.library.find(icon))) this.warn(icon, `Unknown icon '${icon}' was left out`);
      return compose((item) => this.library.find(item), style, w, h);
    }
    const { participant, symbol = "general" } = style;
    if (name === "umllifeline" && participant && !isDrawn(participant.toLowerCase())) {
      this.warn(participant, `The '${participant}' of a lifeline was drawn as a box`);
    }
    if (BPMN_SHAPES.includes(name) && !hasBpmnSymbol(symbol)) {
      this.warn(symbol, `Unknown BPMN symbol '${symbol}' was left out`);
    }
    const stencil = name.startsWith("stencil(")
      ? await readInlineStencil(style.shape ?? "")
      : basicShape(name, style, w, h) ?? (await this.library.find(name));
    if (!stencil) return [];
    if (findFirst(stencil, "text")) this.warn(name, `Text inside the shape '${name}' was left out`);
    return drawStencil(stencil, style, [0, 0, w, h], undefined, undefined, await this.findIcons(stencil));
  }

  /** The stencils that are part of this one. */
  private async findIcons(stencil: Element): Promise<Icons> {
    const icons = new Map<string, Element>();
    const waiting = [stencil];
    while (waiting.length) {
      for (const element of findAll(waiting.pop()!, "include-shape")) {
        const name = attribute(element, "name");
        if (icons.has(name)) continue;
        const icon = await this.library.find(name);
        if (icon) {
          icons.set(name, icon);
          waiting.push(icon);
        } else {
          this.warn(name, `Unknown icon '${name}' was left out`);
        }
      }
    }
    return icons;
  }
}
