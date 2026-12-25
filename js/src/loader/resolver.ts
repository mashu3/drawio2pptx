/**
 * Decides how each draw.io shape is drawn in PowerPoint.
 *
 * Order: a matching PowerPoint shape, the draw.io stencil, and finally a rectangle.
 * Loader and writer contain no icon-library specific decisions.
 */
import { lookup } from "../data/lookup";
import { findPreset, PARALLELOGRAM_SKEW, RECTANGULAR_SHAPES, styleNumber, type StyleValues } from "../data/shapes";
import { findFirst } from "../dom";
import type { ConversionLogger } from "../logger";
import type { VectorPart } from "../model/model";
import { basicShape, hasSymbol } from "../stencil/basic";
import { hasBpmnSymbol } from "../stencil/bpmn";
import { COMPOSITES, drawStencil, iconName } from "../stencil/drawing";
import type { StencilLibrary } from "../stencil/library";
import { cylinderLid } from "./labels";

/** How to draw a shape: as its parts or, if there are none, as a PowerPoint shape. */
export interface ResolvedShape {
  preset: string;
  adjustments: number[];
  parts: VectorPart[];
}

/** Adjustments that give a PowerPoint shape the proportions it has in draw.io. */
function getAdjustments(preset: string, shapeType: string, style: StyleValues, w: number, h: number): number[] {
  if (preset === "parallelogram") return [PARALLELOGRAM_SKEW];
  if (preset === "cube") return [0.51666]; // The top face is closer to a square
  if (shapeType === "cylinder3") return [(2 * cylinderLid(style, h)) / Math.min(w, h)];
  if (shapeType === "step" && "size" in style) {
    return [Math.max(0.02, Math.min(0.6, (styleNumber(style, "size", 0) / w) * 1.5))];
  }
  return [];
}

/** Finds the look of shapes. */
export class ShapeResolver {
  private readonly warned = new Set<string>();

  constructor(private readonly library: StencilLibrary, private readonly logger: ConversionLogger) {}

  async resolve(shapeType: string, style: StyleValues, w: number, h: number): Promise<ResolvedShape> {
    const preset = findPreset(shapeType);
    if (preset) return { preset, adjustments: getAdjustments(preset, shapeType, style, w, h), parts: [] };
    const parts = await this.draw(shapeType, style, w, h);
    if (!parts.length && !RECTANGULAR_SHAPES.has(shapeType)) {
      this.warn(shapeType, `Unsupported shape '${shapeType}' was drawn as a rectangle`);
    }
    return { preset: "rect", adjustments: [], parts };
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
    if (name === "umllifeline" && participant && !hasSymbol(participant)) {
      this.warn(participant, `The '${participant}' of a lifeline was drawn as a box`);
    }
    if (name === "mxgraph.bpmn.shape" && !hasBpmnSymbol(symbol)) {
      this.warn(symbol, `Unknown BPMN symbol '${symbol}' was left out`);
    }
    const stencil = basicShape(name, style, w, h) ?? (await this.library.find(name));
    if (!stencil) return [];
    if (findFirst(stencil, "text")) this.warn(name, `Text inside the shape '${name}' was left out`);
    return drawStencil(stencil, style, [0, 0, w, h]);
  }
}
