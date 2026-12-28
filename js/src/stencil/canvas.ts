/** Collects what is drawn on a canvas as vector parts (px coordinates relative to the shape). */
import { lookup } from "../data/lookup";
import { styleNumber, type StyleValues } from "../data/shapes";
import { DEFAULT_FONT_FAMILY, textWidth } from "../fonts";
import type { Point } from "../geom/polyline";
import {
  create, Gradient, Label, SHAPE_FILL, SHAPE_STROKE, TextParagraph, TextRun, VectorPart, type Command,
} from "../model/model";
import { modulo } from "../numbers";
import { edgesOf, flatten, splitForEvenOdd } from "./winding";

export type Color = string | null;

const DIRECTIONS = ["east", "south", "west", "north"]; // Clockwise
const KAPPA = 0.5522847498;
const MASK_SIZE = 256;
/** Of an icon. The rest is left out. */
const MAX_PARTS = 5000;
const LINE_HEIGHT = 1.2;
/** Characters that XML does not allow, and halves of others. */
const NOT_IN_XML = /[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff\p{Surrogate}]/gu;

/** Convert an SVG arc to Bezier curves (SVG 1.1, appendix F.6). */
function arcToCurves(
  [x0, y0]: Point, rx: number, ry: number, rotation: number, largeArc: boolean, sweep: boolean, [x, y]: Point,
): Command[] {
  [rx, ry] = [Math.abs(rx), Math.abs(ry)];
  if (x0 === x && y0 === y) return [];
  if (rx === 0 || ry === 0) return [["L", x, y]];
  const phi = (rotation * Math.PI) / 180;
  const [cosPhi, sinPhi] = [Math.cos(phi), Math.sin(phi)];
  const [dx, dy] = [(x0 - x) / 2, (y0 - y) / 2];
  const x1 = cosPhi * dx + sinPhi * dy;
  const y1 = -sinPhi * dx + cosPhi * dy;
  const scale = (x1 / rx) ** 2 + (y1 / ry) ** 2;
  if (scale > 1) {
    rx *= Math.sqrt(scale);
    ry *= Math.sqrt(scale);
  }
  const denominator = (rx * y1) ** 2 + (ry * x1) ** 2;
  let factor = Math.sqrt(Math.max(0, ((rx * ry) ** 2 - denominator) / denominator));
  if (largeArc === sweep) factor = -factor;
  const [cxp, cyp] = [(factor * rx * y1) / ry, (-factor * ry * x1) / rx];
  const cx = cosPhi * cxp - sinPhi * cyp + (x0 + x) / 2;
  const cy = sinPhi * cxp + cosPhi * cyp + (y0 + y) / 2;
  const start = Math.atan2((y1 - cyp) / ry, (x1 - cxp) / rx);
  let delta = Math.atan2((-y1 - cyp) / ry, (-x1 - cxp) / rx) - start;
  if (sweep && delta < 0) delta += 2 * Math.PI;
  else if (!sweep && delta > 0) delta -= 2 * Math.PI;
  const count = Math.max(1, Math.ceil(Math.abs(delta) / (Math.PI / 2) - 1e-9));
  const step = delta / count;
  const handle = (4 / 3) * Math.tan(step / 4);
  const point = (ux: number, uy: number): Point => [
    cx + rx * ux * cosPhi - ry * uy * sinPhi, cy + rx * ux * sinPhi + ry * uy * cosPhi,
  ];
  return Array.from({ length: count }, (_, i): Command => {
    const [a, b] = [start + i * step, start + (i + 1) * step];
    const c1 = point(Math.cos(a) - handle * Math.sin(a), Math.sin(a) + handle * Math.cos(a));
    const c2 = point(Math.cos(b) + handle * Math.sin(b), Math.sin(b) - handle * Math.cos(b));
    const end = i === count - 1 ? [x, y] as Point : point(Math.cos(b), Math.sin(b));
    return ["C", ...c1, ...c2, ...end];
  });
}

export type Bounds = [x: number, y: number, w: number, h: number];

export function rectCommands(x: number, y: number, w: number, h: number): Command[] {
  return [["M", x, y], ["L", x + w, y], ["L", x + w, y + h], ["L", x, y + h], ["Z"]];
}

function roundRectCommands(x: number, y: number, w: number, h: number, rx: number, ry: number): Command[] {
  const [kx, ky] = [rx * (1 - KAPPA), ry * (1 - KAPPA)];
  const [right, bottom] = [x + w, y + h];
  return [
    ["M", x + rx, y], ["L", right - rx, y], ["C", right - kx, y, right, y + ky, right, y + ry],
    ["L", right, bottom - ry], ["C", right, bottom - ky, right - kx, bottom, right - rx, bottom],
    ["L", x + rx, bottom], ["C", x + kx, bottom, x, bottom - ky, x, bottom - ry],
    ["L", x, y + ry], ["C", x, y + ky, x + kx, y, x + rx, y], ["Z"],
  ];
}

function ellipseCommands(x: number, y: number, w: number, h: number): Command[] {
  const [rx, ry] = [w / 2, h / 2];
  const [cx, cy] = [x + rx, y + ry];
  const [kx, ky] = [rx * KAPPA, ry * KAPPA];
  return [
    ["M", x, cy], ["C", x, cy - ky, cx - kx, y, cx, y],
    ["C", cx + kx, y, x + w, cy - ky, x + w, cy],
    ["C", x + w, cy + ky, cx + kx, y + h, cx, y + h],
    ["C", cx - kx, y + h, x, cy + ky, x, cy], ["Z"],
  ];
}

/** Cosine and sine of quarter turns, which Math.cos and Math.sin only get almost right. */
const QUARTERS: Record<number, Point> = { 0: [1, 0], 90: [0, 1], 180: [-1, 0], 270: [0, -1] };

/** Turn a vector clockwise (degrees). */
function turnVector([x, y]: Point, angle: number): Point {
  const radians = (angle * Math.PI) / 180;
  const [cos, sin] = QUARTERS[modulo(angle, 360)] ?? [Math.cos(radians), Math.sin(radians)];
  return [x * cos - y * sin, x * sin + y * cos];
}

/** How the next path or text is painted. */
export interface PaintState {
  fill: Color;
  stroke: Color;
  strokeWidth: number;
  dashed: boolean;
  alpha: number;
  fillAlpha: number;
  strokeAlpha: number;
  gradient: Gradient | null;
  fontColor: Color;
  fontFamily: string | null;
  fontSize: number;
  /** 1 for bold, 2 for italic, 4 for underlined and 8 for struck out text. */
  fontStyle: number;
  /** Where the origin was moved to. */
  dx: number;
  dy: number;
  /** Of the stencils that are part of the drawing. */
  direction: string;
}

/** Draws on a shape of the given size, which can be turned by its direction. */
export class Canvas {
  readonly parts: VectorPart[] = [];
  readonly texts: Label[] = [];
  /** The area to draw in. What is turned by 90 degrees is laid out in swapped bounds and then rotated. */
  readonly bounds: Bounds;
  isSideways: boolean;
  state: PaintState;
  private commands: Command[] = [];
  private position: Point = [0, 0];
  private start: Point = [0, 0];
  private isOpen = false;
  private readonly angle: number;
  private readonly center: Point;
  private readonly opacity: number;
  private readonly saved: PaintState[] = [];

  constructor(readonly style: StyleValues, [x, y, w, h]: Bounds) {
    this.angle = lookup({ south: 90, west: 180, north: 270 }, style.direction ?? "") ?? 0;
    this.opacity = Math.min(Math.max(styleNumber(style, "opacity", 100) / 100, 0), 1);
    this.center = [x + w / 2, y + h / 2];
    this.isSideways = this.angle % 180 === 90;
    this.bounds = this.isSideways ? [x + (w - h) / 2, y + (h - w) / 2, h, w] : [x, y, w, h];
    this.state = {
      fill: SHAPE_FILL, stroke: SHAPE_STROKE, strokeWidth: styleNumber(style, "strokeWidth", 1),
      dashed: style.dashed === "1", alpha: 1, fillAlpha: 1, strokeAlpha: 1, gradient: null, fontColor: null,
      fontFamily: null, fontSize: 11, fontStyle: 0, dx: 0, dy: 0, direction: "",
    };
  }

  /** Set the opacity. As in draw.io, it replaces the one of the shape, which parts are multiplied with later. */
  setAlpha(alpha: number): void {
    this.state.alpha = this.opacity ? alpha / this.opacity : 0;
  }

  begin(): void {
    this.commands = [];
    this.start = this.position;
    this.isOpen = false;
  }

  move(x: number, y: number): void {
    this.start = this.position = [x, y];
    this.isOpen = false;
  }

  /**
   * draw.io may go on drawing after "close" without a new "move". PowerPoint hides the
   * whole shape in that case, so every outline has to begin with its own "M".
   */
  private add(commands: Command[]): void {
    if (!commands.length) return;
    if (!this.isOpen) {
      this.start = this.position;
      this.commands.push(["M", ...this.start]);
      this.isOpen = true;
    }
    this.commands.push(...commands);
    this.position = commands[commands.length - 1].slice(-2) as Point;
  }

  line(x: number, y: number): void {
    this.add([["L", x, y]]);
  }

  curve(x1: number, y1: number, x2: number, y2: number, x: number, y: number): void {
    this.add([["C", x1, y1, x2, y2, x, y]]);
  }

  quad(x1: number, y1: number, x: number, y: number): void {
    const [px, py] = this.position;
    this.add([[
      "C", px + ((x1 - px) * 2) / 3, py + ((y1 - py) * 2) / 3, x + ((x1 - x) * 2) / 3, y + ((y1 - y) * 2) / 3, x, y,
    ]]);
  }

  arc(rx: number, ry: number, rotation: number, large: boolean, sweep: boolean, x: number, y: number): void {
    this.add(arcToCurves(this.position, rx, ry, rotation, large, sweep, [x, y]));
  }

  close(): void {
    if (!this.isOpen) return;
    this.commands.push(["Z"]);
    this.position = this.start;
    this.isOpen = false;
  }

  rect(x: number, y: number, w: number, h: number): void {
    this.commands = rectCommands(x, y, w, h);
  }

  roundRect(x: number, y: number, w: number, h: number, rx: number, ry: number): void {
    this.commands = roundRectCommands(x, y, w, h, Math.min(rx, w / 2), Math.min(ry, h / 2));
  }

  ellipse(x: number, y: number, w: number, h: number): void {
    this.commands = ellipseCommands(x, y, w, h);
  }

  /** Write text. The position is the one of its left or right end or its middle, which it is turned around. */
  text(text: string, x: number, y: number, align = "left", verticalAlign = "top", rotation = 0): void {
    text = text.replace(NOT_IN_XML, "");
    const { fontSize: size, fontStyle, fontFamily, fontColor, alpha } = this.state;
    if (!text.trim() || !(size > 0)) return;
    const hasFlag = (flag: number) => (fontStyle & flag) !== 0;
    const lines = text.split("\n");
    const w = Math.max(...lines.map((line) => textWidth(line, size, hasFlag(1))));
    const h = lines.length * size * LINE_HEIGHT;
    const dx = lookup({ center: w / 2, right: w }, align) ?? 0;
    const dy = lookup({ middle: h / 2, bottom: h }, verticalAlign) ?? 0;
    const [offsetX, offsetY] = turnVector([w / 2 - dx, h / 2 - dy], rotation);
    this.addText(create(Label, {
      paragraphs: lines.map((line) => create(TextParagraph, {
        runs: [create(TextRun, {
          text: line, font_family: fontFamily ?? DEFAULT_FONT_FAMILY, font_size: size, font_color: fontColor,
          bold: hasFlag(1), italic: hasFlag(2), underline: hasFlag(4), strike: hasFlag(8),
        })],
        align: align === "left" || align === "right" ? align : "center",
      })),
      w, h, inside: false, word_wrap: false, opacity: alpha * this.opacity,
    }), [x + offsetX, y + offsetY], rotation);
  }

  /** Add a text with this center. Its size is the one before it is turned. */
  private addText(text: Label, center: Point, rotation: number): void {
    const [cx, cy] = this.turn(center);
    const angle = modulo(rotation + this.angle, 360);
    const vertical = angle === 270;
    const [w, h] = vertical ? [text.h, text.w] : [text.w, text.h];
    this.texts.push(Object.assign(text, {
      x: cx - w / 2, y: cy - h / 2, w, h, vertical, rotation: vertical ? 0 : angle,
    }));
  }

  /** Add what was drawn on another canvas. */
  include(other: Canvas, strokeWidth: number | null = null): void {
    for (const part of other.parts) {
      part.commands = this.rotate(part.commands);
      if (strokeWidth !== null) part.stroke_width = strokeWidth;
      this.parts.push(part);
    }
    for (const text of other.texts) {
      const center: Point = [text.x + text.w / 2, text.y + text.h / 2];
      if (text.vertical) [text.w, text.h] = [text.h, text.w];
      this.addText(text, center, text.vertical ? 270 : text.rotation);
    }
  }

  save(): void {
    this.saved.push({ ...this.state });
  }

  restore(): void {
    this.state = this.saved.pop() ?? this.state;
  }

  /** The gradient for an outline that is already turned. */
  private turnGradient(): Gradient | null {
    const { gradient } = this.state;
    if (!gradient) return null;
    const direction = DIRECTIONS[(DIRECTIONS.indexOf(gradient.direction) + this.angle / 90) % 4];
    return create(Gradient, { ...gradient, direction });
  }

  paint(useFill: boolean, useStroke: boolean): void {
    const { state } = this;
    const fill = useFill ? state.fill : null;
    const stroke = useStroke ? state.stroke : null;
    if (this.commands.length && (fill || stroke) && this.parts.length < MAX_PARTS) {
      const commands = this.rotate(this.commands);
      const outline = create(VectorPart, {
        commands, fill, stroke, stroke_width: state.strokeWidth, dashed: state.dashed,
        fill_alpha: state.alpha * state.fillAlpha, stroke_alpha: state.alpha * state.strokeAlpha,
        gradient: fill ? this.turnGradient() : null,
      });
      const areas = fill ? splitForEvenOdd(commands) : [];
      if (areas.length > 1) {
        this.parts.push(...areas.map((area) => create(VectorPart, { ...outline, commands: area, stroke: null })));
        outline.fill = outline.gradient = null;
      }
      if (outline.fill || outline.stroke) this.parts.push(outline);
    }
    this.begin();
  }

  private turn([x, y]: Point): Point {
    if (!this.angle) return [x, y];
    const [cos, sin] = this.angle === 90 ? [0, 1] : this.angle === 180 ? [-1, 0] : [0, -1];
    const [cx, cy] = this.center;
    const [dx, dy] = [x - cx, y - cy];
    return [cx + dx * cos - dy * sin, cy + dx * sin + dy * cos];
  }

  private rotate(commands: Command[]): Command[] {
    if (!this.angle) return commands;
    return commands.map(([op, ...values]) => {
      const points: number[] = [];
      for (let index = 0; index < values.length; index += 2) {
        points.push(...this.turn([values[index]!, values[index + 1]!]));
      }
      return [op, ...points] as Command;
    });
  }
}

/** The area filled by a path, with holes, on a grid: a number for each row, with a bit for each column. */
function fillMask(commands: Command[], x: number, y: number, scale: number): bigint[] {
  const mask = new Array<bigint>(MASK_SIZE).fill(0n);
  for (const outline of flatten(commands)) {
    const points = outline.map(([px, py]): Point => [(px - x) * scale - 0.5, (py - y) * scale - 0.5]);
    for (const [[x1, y1], [x2, y2]] of edgesOf(points)) {
      const end = Math.min(Math.ceil(Math.max(y1, y2)), MASK_SIZE);
      for (let row = Math.max(Math.ceil(Math.min(y1, y2)), 0); row < end; row++) {
        // Flip everything left of each crossing. What is flipped an odd number of times is inside
        const crossing = Math.ceil(x1 + ((row - y1) * (x2 - x1)) / (y2 - y1));
        mask[row] ^= (1n << BigInt(Math.min(Math.max(crossing, 0), MASK_SIZE))) - 1n;
      }
    }
  }
  return mask;
}

/** The cells of the grid that the line along a path goes through. */
function lineMask(commands: Command[], x: number, y: number, scale: number): bigint[] {
  const mask = new Array<bigint>(MASK_SIZE).fill(0n);
  for (const outline of flatten(commands, 2)) {
    const points = outline.map(([px, py]): Point => [(px - x) * scale, (py - y) * scale]);
    for (const [index, [x2, y2]] of points.slice(1).entries()) {
      const [x1, y1] = points[index];
      const length = Math.max(Math.abs(x2 - x1), Math.abs(y2 - y1));
      const count = Math.min(Math.max(Math.ceil(2 * length), 1), 4 * MASK_SIZE);
      for (let step = 0; step <= count; step++) {
        const [column, row] = [x1 + ((x2 - x1) * step) / count, y1 + ((y2 - y1) * step) / count].map(Math.floor);
        if (column >= 0 && column < MASK_SIZE && row >= 0 && row < MASK_SIZE) mask[row] |= 1n << BigInt(column);
      }
    }
  }
  return mask;
}

/** Leave out the cells at the edge of an area. */
function shrink(mask: bigint[]): bigint[] {
  return mask.map((row, index) => row & (row << 1n) & (row >> 1n) & (mask[index - 1] ?? 0n) & (mask[index + 1] ?? 0n));
}

function overlaps(a: bigint[], b: bigint[]): boolean {
  return a.some((bits, row) => bits & (b[row] ?? 0n));
}

function unite(a: bigint[], b: bigint[]): bigint[] {
  return a.map((bits, row) => bits | (b[row] ?? 0n));
}

function hasSamePaint(a: VectorPart, b: VectorPart): boolean {
  return (["fill", "stroke", "stroke_width", "dashed", "fill_alpha", "stroke_alpha"] as const).every(
    (key) => a[key] === b[key],
  ) && JSON.stringify(a.gradient) === JSON.stringify(b.gradient);
}

/** Parts of an icon. Comparing more takes too long. */
const MAX_MERGED = 2000;

/**
 * Join neighboring parts that are painted alike, so an icon needs fewer shapes.
 *
 * Overlapping areas would cancel out within one path, so overlapping parts stay separate. So do areas that
 * hide the line of an earlier part.
 */
export function merge(parts: VectorPart[], [x, y, w, h]: Bounds): VectorPart[] {
  const merged: VectorPart[] = [];
  let covered: bigint[] = [];
  let lines: bigint[] = [];
  const scale = MASK_SIZE / (Math.max(w, h) || 1);
  for (const [index, part] of parts.entries()) {
    const last = merged[merged.length - 1];
    const alike = last !== undefined && hasSamePaint(last, part);
    if (index >= MAX_MERGED || (!alike && !(index + 1 < parts.length && hasSamePaint(part, parts[index + 1])))) {
      merged.push(part);
      continue;
    }
    const mask = part.fill ? fillMask(part.commands, x, y, scale) : [];
    const line = part.fill && part.stroke ? lineMask(part.commands, x, y, scale) : [];
    if (alike && !overlaps(mask, covered) && !overlaps(shrink(mask), lines)) {
      last.commands = [...last.commands, ...part.commands];
      covered = unite(mask, covered);
      lines = unite(line, lines);
    } else {
      merged.push(part);
      covered = mask;
      lines = line;
    }
  }
  return merged;
}
