/** Converts color strings to RRGGBB. */
import { COLOR_NAMES } from "../data/colors";
import { lookup } from "../data/lookup";

/** Read a hexadecimal color, rgb(…) or a color name of CSS. */
export function parseColorName(text: string | null | undefined): string | null {
  const color = (text ?? "").trim();
  const hex = /^#([0-9A-F]{3}|[0-9A-F]{6})$/i.exec(color)?.[1];
  if (hex) return (hex.length === 3 ? hex.replace(/./g, "$&$&") : hex).toUpperCase();
  const rgb = /^rgb\s*\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)\s*\)$/.exec(color);
  if (rgb) {
    const parts = rgb.slice(1).map((value) => Math.min(Number(value), 255).toString(16).padStart(2, "0"));
    return parts.join("").toUpperCase();
  }
  return lookup(COLOR_NAMES, color.toLowerCase()) ?? null;
}

/** Read a color of draw.io, which can also be light-dark(…, …). The one of the light mode counts. */
export function parseColor(text: string | null | undefined): string | null {
  const color = (text ?? "").trim();
  const inner = /^light-dark\s*\((.*)\)$/.exec(color)?.[1];
  if (inner === undefined) return parseColorName(color);
  let depth = 0;
  for (const [index, char] of Array.from(inner).entries()) {
    if (char === "(") depth += 1;
    else if (char === ")") depth -= 1;
    else if (char === "," && depth === 0) return parseColor(Array.from(inner).slice(0, index).join(""));
  }
  return parseColor(inner);
}
