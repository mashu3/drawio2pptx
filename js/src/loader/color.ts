/** Converts color strings to RRGGBB. */
import { COLOR_NAMES } from "../data/colors";
import { lookup } from "../data/lookup";
import { modulo } from "../numbers";

const NUMBER = "\\s*([\\d.]+)";
const COMMA = "(?:\\s*,|(?=\\s))";
const ALPHA = "(?:\\s*[,/]\\s*([\\d.]+)(%?))?\\s*\\)$";
const RGB = new RegExp(`^rgba?\\s*\\(${NUMBER}${COMMA}${NUMBER}${COMMA}${NUMBER}${ALPHA}`, "i");
const HSL = new RegExp(`^hsla?\\s*\\(${NUMBER}(?:deg)?${COMMA}${NUMBER}%${COMMA}${NUMBER}%${ALPHA}`, "i");

function toHex(parts: number[]): string {
  return parts.map((part) => Math.min(Math.floor(part + 0.5), 255).toString(16).padStart(2, "0")).join("").toUpperCase();
}

function hslToRgb(hue: number, saturation: number, lightness: number): number[] {
  const [s, l] = [Math.min(saturation, 100) / 100, Math.min(lightness, 100) / 100];
  return [0, 8, 4].map((offset) => {
    const k = modulo(offset + hue / 30, 12);
    return 255 * (l - s * Math.min(l, 1 - l) * Math.max(-1, Math.min(k - 3, 9 - k, 1)));
  });
}

/** Return the first color of light-dark(…, …), and any other text unchanged. */
function lightMode(text: string): string {
  text = text.trim();
  const inner = /^light-dark\s*\((.*)\)$/.exec(text)?.[1];
  if (inner === undefined) return text;
  let depth = 0;
  for (let index = 0; index < inner.length; index++) {
    if (inner[index] === "(") depth += 1;
    else if (inner[index] === ")") depth -= 1;
    else if (inner[index] === "," && depth === 0) return lightMode(inner.slice(0, index));
  }
  return lightMode(inner);
}

/** A color as RRGGBB, or null, and its opacity (0 to 1). */
function splitColor(value: string | null | undefined): [color: string | null, alpha: number] {
  const text = lightMode(value ?? "");
  const hex = /^#(?:([0-9A-F]{3})|([0-9A-F]{6})([0-9A-F]{2})?)$/i.exec(text);
  if (hex) {
    const color = hex[1] ? hex[1].replace(/./g, "$&$&") : hex[2];
    return [color.toUpperCase(), hex[3] ? parseInt(hex[3], 16) / 255 : 1];
  }
  const rgb = RGB.exec(text);
  const match = rgb ?? HSL.exec(text);
  if (match) {
    const parts = match.slice(1, 4).map(Number);
    const alpha = match[4] ? Number(match[4]) / (match[5] ? 100 : 1) : 1;
    if ([...parts, alpha].some(Number.isNaN)) return [null, 1];
    const [first, second, third] = parts;
    return [toHex(rgb ? parts : hslToRgb(first, second, third)), Math.min(alpha, 1)];
  }
  return [lookup(COLOR_NAMES, text.toLowerCase()) ?? null, 1];
}

/** Read a color of draw.io or CSS. Of light-dark(…, …), the one of the light mode counts. */
export function parseColor(text: string | null | undefined): string | null {
  return splitColor(text)[0];
}

/** The opacity (0 to 1) that a color such as rgba(255, 0, 0, 0.5) contains. */
export function parseAlpha(text: string | null | undefined): number {
  return splitColor(text)[1];
}
