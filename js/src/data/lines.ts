/** Dash patterns and arrowheads of draw.io, and what they are called in PowerPoint. */
import type { Arrow } from "../model/model";
import { lookup } from "./lookup";

const DASH_PATTERNS: Record<string, string> = {
  dashed: "dash",
  dash: "dash",
  dotted: "dot",
  dot: "dot",
  dashdot: "dashDot",
  dashdotdot: "lgDashDotDot",
  longdash: "lgDash",
  longdashdot: "lgDashDot",
  solid: "solid",
  none: "solid",
};

/** Hatchings, by their name in DrawingML. */
export const FILL_PATTERNS: Record<string, string> = {
  hachure: "wdUpDiag", hatch: "wdUpDiag", zigzag: "wdUpDiag",
  "cross-hatch": "openDmnd",
  dots: "pct20",
  dashed: "dashUpDiag",
  "zigzag-line": "zigZag",
};

/** Type, width and length of an arrowhead in PowerPoint. */
type ArrowLook = [type: string, width: string, length: string];

/** Parts of the size in the style and of the line width. */
type Part = [ofSize: number, ofWidth: number];

/**
 * Arrowheads that PowerPoint has: their name there, and how long and wide they are in draw.io. All others are drawn
 * as shapes (see geom/arrowheads.ts). Diamonds are among them, because the ones of PowerPoint lie half behind the end
 * of the line.
 */
const ARROWS: Record<string, [type: string, length: Part, width: Part]> = {
  classic: ["stealth", [1, 3.24], [1, 3.24]],
  classicthin: ["stealth", [1, 3.5], [0.67, 2.63]],
  block: ["triangle", [1, 2.62], [1, 2.62]],
  blockthin: ["triangle", [1, 2.62], [0.67, 2.06]],
  open: ["arrow", [1, 1], [1, 1]],
  openthin: ["arrow", [1, 1], [0.67, 0.67]],
  oval: ["oval", [1, 1], [1, 1]],
};

/** The sizes of arrowheads in PowerPoint, in line widths. For thin lines they are those of a line of 2 pt. */
const ARROW_SIZES: [string, number][] = [["sm", 2], ["med", 3], ["lg", 5]];
const LEAST_WIDTH = 8 / 3;

/** How far the size may be off (as a part of it) before an arrowhead is drawn as a shape. */
const TOLERANCE = 0.35;

/** Size (px) of arrowheads in draw.io if the style has none. */
export const DEFAULT_ARROW_SIZE = 6;

/** Arrowheads that look the same whether they are filled or not. */
const OPEN_ARROWS = ["open", "openthin"];

/** Return the name of a dash pattern in DrawingML, or null. */
export function mapDashPattern(name: string | null): string | null {
  return lookup(DASH_PATTERNS, (name ?? "").toLowerCase()) ?? null;
}

/**
 * Return the arrowhead of PowerPoint that looks like one of draw.io, or null. PowerPoint has no hollow or
 * hatched ones, none with a color or opacity of their own, and only three sizes.
 */
export function findNativeArrow(arrow: Arrow | null, lineWidth: number): ArrowLook | null {
  if (!arrow || arrow.fill || arrow.stroke || arrow.pattern) return null;
  const name = arrow.type.toLowerCase();
  if (arrow.line_width !== null || (arrow.fill_opacity !== null && !OPEN_ARROWS.includes(name))) return null;
  const found = lookup(ARROWS, name);
  if (!found || (!arrow.filled && !OPEN_ARROWS.includes(name))) return null;
  const size = Math.max(arrow.size ?? DEFAULT_ARROW_SIZE, 1);
  const findStep = ([ofSize, ofWidth]: Part): string | null => {
    const wanted = size * ofSize + lineWidth * ofWidth;
    const steps = ARROW_SIZES.map(([step, factor]): [string, number] => [
      step, Math.abs(factor * Math.max(lineWidth, LEAST_WIDTH) - wanted),
    ]);
    const [best, difference] = steps.reduce((a, b) => (b[1] < a[1] ? b : a));
    return difference > wanted * TOLERANCE ? null : best;
  };
  const [length, width] = [findStep(found[1]), findStep(found[2])];
  return length && width ? [found[0], width, length] : null;
}
