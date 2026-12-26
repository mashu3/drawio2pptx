/** Conversions between px, pt and EMU (at 96 DPI). */

export const EMU_PER_PX = 9525;
const EMU_PER_PT = 12700;
const MAX_LINE_WIDTH = 20116800; // PowerPoint cannot open files with wider lines
export const PT_PER_PX = 0.75;

export function pxToEmu(px: number): number {
  return Math.trunc(px * EMU_PER_PX);
}

/** Convert px to EMU by way of points, as the width of lines is. */
export function lineWidthToEmu(px: number): number {
  return Math.min(Math.trunc(px * PT_PER_PX * EMU_PER_PT), MAX_LINE_WIDTH);
}

/** Convert points to the hundredths of a point that PowerPoint stores. */
export function ptToHundredths(pt: number): number {
  return Math.trunc(Math.trunc(pt * EMU_PER_PT) / (EMU_PER_PT / 100));
}
