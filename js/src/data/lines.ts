/** Dash patterns and arrowheads of draw.io, and what they are called in PowerPoint. */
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

/** Type, width and length of arrowheads. */
type ArrowLook = [type: string, width: string, length: string];

const ARROWS: Record<string, ArrowLook> = {
  classic: ["stealth", "med", "med"],
  block: ["stealth", "med", "med"],
  classicthin: ["stealth", "sm", "sm"],
  blockthin: ["stealth", "sm", "sm"],
  open: ["arrow", "med", "med"],
  openthin: ["arrow", "sm", "sm"],
  oval: ["oval", "med", "med"],
  diamond: ["diamond", "med", "med"],
  diamondthin: ["diamond", "sm", "sm"],
  cross: ["stealth", "med", "med"],
  crossthin: ["stealth", "sm", "sm"],
  dash: ["triangle", "sm", "sm"],
  dashthin: ["triangle", "sm", "sm"],
  line: ["triangle", "sm", "sm"],
  linethin: ["triangle", "sm", "sm"],
};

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
