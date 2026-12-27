/**
 * Decides how each draw.io shape is drawn in PowerPoint.
 *
 * Order: a matching PowerPoint shape, the draw.io stencil, and finally a rectangle.
 * Loader and writer contain no icon-library specific decisions.
 */
import { lookup } from "../data/lookup";
import { findPreset, RECTANGULAR_SHAPES, slantSize, styleNumber, type StyleValues } from "../data/shapes";
import { attribute, findAll } from "../dom";
import type { ConversionLogger } from "../logger";
import type { Label, VectorPart } from "../model/model";
import { basicShape, hasRoundCorners, isDrawn } from "../stencil/basic";
import { BPMN_SHAPES, hasBpmnSymbol } from "../stencil/bpmn";
import { COMPOSITES, drawStencil, iconName, type Drawing, type Icons } from "../stencil/drawing";
import { readInlineStencil, type StencilLibrary } from "../stencil/library";
import { ScriptError } from "../stencil/script";
import { turnedSize, turnParts } from "./frames";
import { cylinderLid } from "./labels";

/** What the arrow of PowerPoint does not have. */
const ARROW_DETAILS = ["notch", "headCrossline", "tailCrossline"];
/** How often a script may ask for stencils that depend on others. */
const MAX_ROUNDS = 10;

/** How to draw a shape: as its parts or, if there are none, as a PowerPoint shape. */
export interface ResolvedShape {
  preset: string;
  adjustments: number[];
  parts: VectorPart[];
  /** Texts that are part of the drawing. */
  texts: Label[];
  /** Nothing is drawn, such as for a table cell without borders. */
  empty: boolean;
}

/** Adjustments that give a PowerPoint shape the proportions it has in draw.io. */
function getAdjustments(preset: string, shapeType: string, style: StyleValues, w: number, h: number): number[] {
  const side = Math.min(w, h);
  const slant = slantSize(shapeType, style, w);
  if (slant !== null) return [slant / side];
  if (preset === "can") return [(2 * cylinderLid(shapeType, style, h)) / side];
  if (preset === "rightArrow") {
    const head = Math.max(0, Math.min(w, styleNumber(style, "dx", 20)));
    return [1 - Math.max(0, Math.min(1, styleNumber(style, "dy", 0.6))), head / side];
  }
  if (preset === "roundRect") return [0.06];
  if (preset === "octagon") return [Math.min(w / 2, h / 2, 2 * Math.max(0, styleNumber(style, "dx", 15))) / side];
  if (preset === "triangle") return [Math.max(0, Math.min(1, styleNumber(style, "dx", 0.5)))];
  return [];
}

/** Whether the PowerPoint shape can look like the one of draw.io with this style. */
function fitsPreset(shapeType: string, style: StyleValues): boolean {
  if (!isDrawn(shapeType)) return true;
  if (["north", "south", "west"].includes(style.direction ?? "") && shapeType !== "rhombus") return false;
  if (shapeType === "rhombus" && style.double === "1") return false;
  if (style.rounded === "1" && hasRoundCorners(shapeType)) return false;
  if (shapeType === "right_arrow" && ARROW_DETAILS.some((key) => styleNumber(style, key, 0))) return false;
  return style.lid !== "0";
}

/** Finds the look of shapes. */
export class ShapeResolver {
  private readonly warned = new Set<string>();

  constructor(private readonly library: StencilLibrary, private readonly logger: ConversionLogger) {}

  async resolve(
    shapeType: string, style: StyleValues, w: number, h: number, label = "", parentStyle: StyleValues | null = null,
  ): Promise<ResolvedShape> {
    if (shapeType === "tablerow" && ["top", "left", "bottom", "right"].some((side) => style[side] === "0")) {
      shapeType = "partialrectangle";
    }
    const preset = findPreset(shapeType);
    if (preset && fitsPreset(shapeType, style)) {
      return { preset, adjustments: getAdjustments(preset, shapeType, style, w, h), parts: [], texts: [], empty: false };
    }
    const drawing = await this.runScript(shapeType, style, w, h, label, parentStyle);
    if (drawing) return { preset: "rect", adjustments: [], ...drawing, empty: !drawing.parts.length };
    const { parts, texts } = await this.draw(shapeType, style, w, h);
    if (shapeType.startsWith("stencil(")) shapeType = "stencil(…)";
    if (!parts.length && !isDrawn(shapeType) && !RECTANGULAR_SHAPES.has(shapeType)) {
      this.warn(shapeType, `Unsupported shape '${shapeType}' was drawn as a rectangle`);
    }
    return { preset: "rect", adjustments: [], parts, texts, empty: !parts.length && isDrawn(shapeType) };
  }

  /** Warn about a shape once per name, because diagrams often repeat the same icon. */
  private warn(name: string, message: string): void {
    if (this.warned.has(name)) return;
    this.warned.add(name);
    this.logger.warn(message);
  }

  /** Draw a shape with a script of draw.io. Returns null if there is none for it. */
  private async runScript(
    name: string, style: StyleValues, w: number, h: number, label: string, parentStyle: StyleValues | null,
  ): Promise<Drawing | null> {
    const scripts = isDrawn(name) ? null : await this.library.findScripts(name);
    if (!scripts) return null;
    // Scripts cannot wait for stencils. They run again once those that they have asked for are there
    const icons = new Map<string, Element | null>();
    for (let round = 0; ; round++) {
      const missing = new Set<string>();
      const find = (icon: string): Element | null => {
        if (!icons.has(icon)) missing.add(icon);
        return icons.get(icon) ?? null;
      };
      let error: ScriptError | null = null;
      let drawing: Drawing = { parts: [], texts: [] };
      try {
        drawing = scripts.draw(name, style, w, h, find, label, parentStyle);
      } catch (reason) {
        if (!(reason instanceof ScriptError)) throw reason;
        error = reason;
      }
      if (missing.size && round < MAX_ROUNDS) {
        for (const icon of missing) icons.set(icon, await this.library.find(icon));
        continue;
      }
      if (!error) return drawing;
      this.warn(name, `The shape '${name}' could not be drawn: ${error.message}`);
      return null;
    }
  }

  private async draw(name: string, style: StyleValues, w: number, h: number): Promise<Drawing> {
    const compose = lookup(COMPOSITES, name);
    if (compose) {
      const icon = iconName(name, style);
      if (icon && !(await this.library.find(icon))) this.warn(icon, `Unknown icon '${icon}' was left out`);
      const parts = await compose((item) => this.library.find(item), style, ...turnedSize(style, w, h));
      return { parts: turnParts(parts, style, w, h), texts: [] };
    }
    const { participant, symbol = "general" } = style;
    if (name === "umllifeline" && participant && !isDrawn(participant.toLowerCase())) {
      this.warn(participant, `The '${participant}' of a lifeline was left out`);
    }
    if (BPMN_SHAPES.includes(name) && !hasBpmnSymbol(symbol)) {
      this.warn(symbol, `Unknown BPMN symbol '${symbol}' was left out`);
    }
    const stencil = name.startsWith("stencil(")
      ? await readInlineStencil(style.shape ?? "")
      : basicShape(name, style, w, h) ?? (await this.library.find(name));
    if (!stencil) return { parts: [], texts: [] };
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
