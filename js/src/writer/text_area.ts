/**
 * The area for text in PowerPoint's own shapes.
 *
 * draw.io uses the whole bounds of a shape, but most shapes of PowerPoint keep text away from their outline.
 */
import { lookup } from "../data/lookup";
import type { Insets } from "../model/model";

/** Between the corner of a box and a circle in it, as a part of the radius. */
const CORNER = 0.29289;

/** What shapes with a fixed form keep free, as fractions of the height, width, height and width. */
const FIXED: Record<string, Insets> = {
  ellipse: [CORNER / 2, CORNER / 2, CORNER / 2, CORNER / 2],
  smileyFace: [CORNER / 2, CORNER / 2, CORNER / 2, CORNER / 2],
  diamond: [0.25, 0.25, 0.25, 0.25],
  flowChartDecision: [0.25, 0.25, 0.25, 0.25],
  triangle: [0.5, 0.25, 0, 0.25],
  flowChartExtract: [0.5, 0.25, 0, 0.25],
  flowChartMerge: [0, 0.25, 0.5, 0.25],
  rtTriangle: [7 / 12, 1 / 12, 1 / 12, 5 / 12],
  pentagon: [0.23607, 0.19098, 0, 0.19098],
  cloud: [3262 / 43200, 2977 / 43200, 4263 / 21600, 4513 / 21600],
  star4: [0.41161, 0.41161, 0.41161, 0.41161],
  star5: [0.38197, 0.30902, 0.23606, 0.30902],
  star6: [0.25, 0.16667, 0.25, 0.16667],
  star8: [0.15355, 0.15355, 0.15355, 0.15355],
  flowChartDocument: [0, 0, 4278 / 21600, 0],
  flowChartPunchedTape: [0.2, 0, 0.2, 0],
  flowChartInputOutput: [0, 0.2, 0, 0.2],
  flowChartManualInput: [0.2, 0, 0, 0],
  flowChartOnlineStorage: [0, 1 / 6, 0, 1 / 6],
  flowChartPredefinedProcess: [0, 0.125, 0, 0.125],
  flowChartInternalStorage: [0.125, 0.125, 0, 0],
};

/** What a shape itself keeps free around its text (px). */
export function textAreaInsets(preset: string, adjustments: number[], w: number, h: number): Insets {
  const fixed = lookup(FIXED, preset);
  if (fixed) return [fixed[0] * h, fixed[1] * w, fixed[2] * h, fixed[3] * w];
  const side = Math.min(w, h);
  const around = (part: number): Insets => [part * h, part * w, part * h, part * w];
  if (preset === "octagon") return Array(4).fill((side * CORNER) / 2) as Insets;
  if (!adjustments.length) return [0, 0, 0, 0];
  const size = side * adjustments[0];
  const slant = Math.min(size / w, 1);
  switch (preset) {
    case "roundRect": return Array(4).fill(Math.min(size, side / 2) * CORNER) as Insets;
    case "can": return [size, 0, size / 2, 0];
    case "parallelogram": return around((1 + 5 * slant) / 12);
    case "trapezoid": return [((2 * slant) / 3) * h, ((2 * slant) / 3) * w, 0, ((2 * slant) / 3) * w];
    case "hexagon": return around((slant <= 0.25 ? 2 + 8 * slant : 1 + 12 * slant) / 24);
    case "chevron": return slant < 0.5 ? [0, slant * w, 0, slant * w] : [0, 0, 0, 0];
    case "rightArrow": {
      const free = (h * (1 - adjustments[0])) / 2;
      return [free, 0, free, side * adjustments[1] * adjustments[0]];
    }
    default: return [0, 0, 0, 0];
  }
}
