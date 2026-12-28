/** Numbers as the Python version reads and rounds them. */

/** Parse a decimal number. Returns null if the text is something else, unlike parseFloat, or too large. */
export function parseNumber(text: string | null | undefined): number | null {
  const trimmed = (text ?? "").trim();
  if (!/^[+-]?(\d+(?:\.\d*)?|\.\d+)(e[+-]?\d+)?$/i.test(trimmed)) return null;
  return Number.isFinite(Number(trimmed)) ? Number(trimmed) : null;
}

/** Parse a whole number without a sign. Returns null if the text is something else, or has more than 9 digits. */
export function parseCount(text: string | null | undefined): number | null {
  return /^[0-9]{1,9}$/.test(text ?? "") ? Number(text) : null;
}

/** Round to a whole number. A half goes to the even neighbor. */
export function round(value: number): number {
  const low = Math.floor(value);
  if (value - low !== 0.5) return Math.round(value);
  return low % 2 === 0 ? low : low + 1;
}

/** Remainder with the sign of the divisor. */
export function modulo(value: number, divisor: number): number {
  return ((value % divisor) + divisor) % divisor;
}
