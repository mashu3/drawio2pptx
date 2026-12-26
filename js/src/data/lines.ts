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

/** Type, width and length of arrowheads. All others are drawn as shapes (see writer/markers.ts). */
type ArrowLook = [type: string, width: string, length: string];

const ARROWS: Record<string, ArrowLook> = {
  classic: ["stealth", "med", "med"],
  block: ["triangle", "med", "med"],
  classicthin: ["stealth", "sm", "sm"],
  blockthin: ["triangle", "sm", "sm"],
  open: ["arrow", "med", "med"],
  openthin: ["arrow", "sm", "sm"],
  oval: ["oval", "med", "med"],
  diamond: ["diamond", "med", "med"],
  diamondthin: ["diamond", "sm", "sm"],
};

/** Arrowheads that look the same whether they are filled or not. */
const OPEN_ARROWS = ["open", "openthin"];

/** Whether PowerPoint has this arrowhead. It has no hollow ones, and none with a color of their own. */
export function isNativeArrow(arrow: Arrow): boolean {
  if (arrow.fill || arrow.stroke) return false;
  const name = arrow.type.toLowerCase();
  return lookup(ARROWS, name) !== undefined && (arrow.filled || OPEN_ARROWS.includes(name));
}

/** Return the name of a dash pattern in DrawingML, or null. */
export function mapDashPattern(name: string | null): string | null {
  return lookup(DASH_PATTERNS, (name ?? "").toLowerCase()) ?? null;
}

/** Return the arrowhead for a type of draw.io and its size (px), or null if there is none. */
export function mapArrow(name: string, size: number | null): ArrowLook | null {
  const look = lookup(ARROWS, name.toLowerCase());
  if (!look) return null;
  if (size === null) return look;
  const step = size <= 6.5 ? "sm" : size <= 10.5 ? "med" : "lg"; // PowerPoint has only three sizes
  return [look[0], step, step];
}
