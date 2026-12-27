/**
 * Places labels in HTML that are more than lines of text: those with tables, or with margins on the right.
 *
 * A text of PowerPoint cannot contain a table, so each cell gets a text box of its own. The columns and rows are as
 * large as in a browser, as far as the size of the text can be estimated.
 */
import { lookup } from "../data/lookup";
import { attribute } from "../dom";
import { create, Label, TextParagraph, type Insets, type TextRun } from "../model/model";
import { parseNumber } from "../numbers";
import { parseColor } from "./color";
import {
  ALIGNMENTS, BLOCK_TAGS, getBlockMargin, getLineSpacing, getMargin, ParagraphBuilder, parseCss, parseLength, type Css,
} from "./html_text";
import { longestWord, measureText } from "./label_images";

/** What browsers use if a table does not say anything else (px). */
const CELL_SPACING = 2;
const CELL_PADDING = 1;
const BORDER_COLOR = "808080";
const BORDER_WIDTHS: Record<string, number> = { thin: 1, medium: 3, thick: 5 };
const NO_BORDER = ["none", "hidden"];
const LINE_STYLES = ["solid", "dashed", "dotted", "double"];
const MAX_SPAN = 100;

type Side = "top" | "right" | "bottom" | "left";
const SIDES: Side[] = ["top", "right", "bottom", "left"];
/** Which of these sides is above, to the right of, below and to the left of lines that run downwards. */
const VERTICAL_SIDES: Record<string, number[]> = { "vertical-rl": [1, 2, 3, 0], "vertical-lr": [3, 2, 1, 0] };
type Sides = [top: number, right: number, bottom: number, left: number];
type Border = [width: number, color: string, dash: Label["border_dash"]];

/** What the elements in an element inherit. */
interface Format {
  run: TextRun;
  align: TextParagraph["align"];
  lineSpacing: number;
  canWrap: boolean;
  /** Where narrow tables are: 0 for left, 0.5 for the center and 1 for right. */
  tableShare: number;
}

interface Length {
  value: number;
  /** Of the size of what is around it. */
  isShare: boolean;
}

/** Something that has a place of its own. "available" is the height that shares count from, if there is one. */
interface Item {
  readonly minWidth: number;
  readonly maxWidth: number;
  getHeight(width: number, available: number | null): number;
  place(x: number, y: number, width: number, height: number, available: number | null, result: Label[]): void;
}

const sum = (values: number[]): number => values.reduce((total, value) => total + value, 0);

function resolve(length: Length | null, whole: number | null): number | null {
  if (!length?.isShare) return length?.value ?? null;
  return whole === null ? null : length.value * whole;
}

function readLength(texts: (string | undefined)[], fontSize: number): Length | null {
  for (const given of texts) {
    const text = (given ?? "").trim();
    if (text.endsWith("%")) {
      const share = parseNumber(text.slice(0, -1));
      if (share !== null) return { value: Math.max(share, 0) / 100, isShare: true };
      continue;
    }
    const length = parseLength(text, fontSize);
    if (length !== null) return { value: Math.max(length, 0), isShare: false };
  }
  return null;
}

function readPadding(css: Css, fontSize: number, fallback = 0): Sides {
  const given = (css.padding ?? "").split(/\s+/).filter(Boolean).slice(0, 4);
  const values = given.length ? given.map((value) => parseLength(value, fontSize) ?? 0) : [fallback];
  // Browsers use the opposite side, or the first one, for what is left out
  return SIDES.map((side, index) =>
    Math.max(parseLength(css[`padding-${side}`], fontSize) ?? values[index] ?? values[index - 2] ?? values[0], 0),
  ) as Sides;
}

/** Browsers ignore a border with such a color, for example "1px solid #12345". */
const WRONG_COLOR = /#(?!(?:[\da-f]{3,4}|[\da-f]{6}|[\da-f]{8})(?:[\s,)]|$))/i;

function readBorders(css: Css, fontSize: number, fallback: Border | null = null): (Border | null)[] {
  return SIDES.map((side) => {
    let [width, color] = fallback ?? [BORDER_WIDTHS.medium, "000000"];
    let style = fallback ? "solid" : "none";
    const names = ["border", `border-${side}`];
    for (const name of names) {
      const text = css[name];
      if (text === undefined || WRONG_COLOR.test(text)) continue;
      [width, color, style] = [BORDER_WIDTHS.medium, "000000", "none"];
      // Colors such as "rgb(0, 0, 0)" contain spaces
      for (const part of text.replaceAll(", ", ",").split(/\s+/).filter(Boolean)) {
        const length = lookup(BORDER_WIDTHS, part.toLowerCase()) ?? parseLength(part, fontSize);
        if (length !== null) width = length;
        else if ([...NO_BORDER, ...LINE_STYLES].includes(part.toLowerCase())) style = part.toLowerCase();
        else color = parseColor(part) ?? color;
      }
    }
    for (const name of names) {
      style = (css[`${name}-style`] ?? style).toLowerCase();
      const length = (css[`${name}-width`] ?? "").toLowerCase();
      width = lookup(BORDER_WIDTHS, length) ?? parseLength(length, fontSize) ?? width;
      color = parseColor(css[`${name}-color`]) ?? color;
    }
    return NO_BORDER.includes(style) || !(width > 0)
      ? null
      : [width, color, style === "dashed" || style === "dotted" ? style : null];
  });
}

function readFill(element: Element, css: Css): string | null {
  return parseColor(css["background-color"] || css.background || attribute(element, "bgcolor"));
}

/** Lines of text. */
class Text implements Item {
  readonly minWidth: number;
  readonly maxWidth: number;
  readonly above: number;
  readonly below: number;

  constructor(readonly paragraphs: TextParagraph[], private readonly canWrap: boolean) {
    this.maxWidth = measureText(paragraphs)[0];
    this.minWidth = canWrap ? Math.min(longestWord(paragraphs), this.maxWidth) : this.maxWidth;
    this.above = paragraphs[0].space_before_pt / 0.75;
    this.below = (paragraphs[paragraphs.length - 1].space_after_pt ?? 0) / 0.75;
  }

  wraps(width: number): boolean {
    return this.canWrap && this.maxWidth > width + 0.01;
  }

  getHeight(width: number): number {
    return this.above + measureText(this.paragraphs, this.wraps(width) ? width : Infinity)[1] + this.below;
  }

  place(x: number, y: number, width: number, height: number, _: number | null, result: Label[]): void {
    result.push(create(Label, {
      paragraphs: this.paragraphs, x, y: y + this.above, w: width, h: Math.max(height - this.above - this.below, 1),
      inside: false, word_wrap: this.wraps(width),
    }));
  }
}

interface BlockLook {
  padding?: Sides;
  borders?: (Border | null)[];
  fill?: string | null;
  height?: Length | null;
  /** Where the content is if the box is higher: 0 for the top and 1 for the bottom. */
  share?: number;
  isCollapsed?: boolean;
}

/** Texts and tables on top of each other, in a box that can have a fill and borders. */
class Block implements Item {
  readonly edges: Sides;
  readonly minWidth: number;
  readonly maxWidth: number;
  readonly borders: (Border | null)[];
  /** Neighbours share their border, so that a half of it belongs to each of them. */
  private readonly outside: number;

  constructor(private readonly children: Item[], private readonly look: BlockLook = {}) {
    const { padding = [0, 0, 0, 0], borders = [null, null, null, null] } = look;
    this.borders = borders;
    this.outside = look.isCollapsed ? 0.5 : 0;
    this.edges = padding.map((space, index) => space + (borders[index]?.[0] ?? 0) * (1 - this.outside)) as Sides;
    const sides = this.edges[1] + this.edges[3];
    this.minWidth = Math.max(0, ...children.map((child) => child.minWidth)) + sides;
    this.maxWidth = Math.max(0, ...children.map((child) => child.maxWidth)) + sides;
  }

  private getHeights(width: number, available: number | null): number[] {
    const inner = Math.max(width - this.edges[1] - this.edges[3], 0);
    return this.children.map((child) => child.getHeight(inner, available));
  }

  getHeight(width: number, available: number | null = null): number {
    const own = resolve(this.look.height ?? null, available) ?? 0;
    return Math.max(sum(this.getHeights(width, available)) + this.edges[0] + this.edges[2], own);
  }

  place(x: number, y: number, width: number, height: number, available: number | null, result: Label[]): void {
    const [top, right, bottom, left] = this.edges;
    const { share = 0 } = this.look;
    const content = create(Label, {});
    const [text] = this.children;
    if (this.children.length === 1 && text instanceof Text) {
      // The text goes into the box itself
      Object.assign(content, {
        paragraphs: text.paragraphs, insets: [top + text.above, left, bottom + text.below, right],
        vertical_align: share === 0 ? "top" : share === 1 ? "bottom" : "middle",
        word_wrap: text.wraps(Math.max(width - left - right, 0)),
      });
    }
    this.placeBox(x, y, width, height, content, result);
    if (content.paragraphs.length) return;
    const heights = this.getHeights(width, available);
    y += top + Math.max(height - top - bottom - sum(heights), 0) * share;
    for (const [index, child] of this.children.entries()) {
      child.place(x + left, y, Math.max(width - left - right, 0), heights[index], available, result);
      y += heights[index];
    }
  }

  /** Add the fill, the borders and the text of the box, if there are any. */
  private placeBox(x: number, y: number, w: number, h: number, label: Label, result: Label[]): void {
    const [first] = this.borders;
    const hasFrame = first && this.borders.every((border) => first.every((value, index) => border?.[index] === value));
    if (hasFrame) {
      // Lines are drawn around the middle of the border
      const inset = first[0] * (0.5 - this.outside);
      [x, y, w, h] = [x + inset, y + inset, w - 2 * inset, h - 2 * inset];
      label.insets = label.insets.map((value) => Math.max(value - inset, 0)) as Insets;
      [label.border_width, label.border, label.border_dash] = first;
    }
    Object.assign(label, { x, y, w: Math.max(w, 1), h: Math.max(h, 1), inside: false, fill: this.look.fill ?? null });
    if (label.paragraphs.length || label.fill || label.border) result.push(label);
    for (const [index, border] of hasFrame ? [] : this.borders.entries()) {
      if (!border) continue;
      const [size, fill] = border;
      const shift = size * this.outside;
      const [lineX, lineY, lineW, lineH] = [
        [x, y - shift, w, size], [x + w - size + shift, y, size, h], [x, y + h - size + shift, w, size],
        [x - shift, y, size, h],
      ][index];
      result.push(create(Label, { x: lineX, y: lineY, w: lineW, h: lineH, inside: false, fill }));
    }
  }
}

interface Cell {
  block: Block;
  row: number;
  column: number;
  rowSpan: number;
  columnSpan: number;
  width: Length | null;
  height: Length | null;
}

/** Add an amount to some sizes, in proportion to the weights or in equal parts if there are none. */
function addSpread(sizes: number[], amount: number, indexes: number[], weights: number[]): void {
  const total = sum(indexes.map((index) => weights[index]));
  const shares = indexes.map((index) => (total > 0 ? (amount * weights[index]) / total : amount / indexes.length));
  for (const [position, index] of indexes.entries()) sizes[index] += shares[position];
}

const range = (start: number, count: number): number[] => Array.from({ length: count }, (_, index) => start + index);

interface TableLook {
  rowHeights: (Length | null)[];
  columns: Map<number, Length>;
  spacing: number;
  frame: Block;
  width: Length | null;
  height: Length | null;
  share: number;
  isRtl: boolean;
}

/** The cells of a table, and the size of its columns and rows. */
class Table implements Item {
  readonly minWidth: number;
  readonly maxWidth: number;
  private readonly lengths: (Length | null)[];
  private readonly mins: number[];
  private readonly maxs: number[];
  private readonly sides: number;
  private readonly layouts = new Map<string, [columns: number[], rows: number[]]>();

  constructor(private readonly cells: Cell[], private readonly look: TableLook) {
    const { spacing, frame, width, columns } = look;
    const count = Math.max(...cells.map((cell) => cell.column + cell.columnSpan));
    this.lengths = range(0, count).map((index) => columns.get(index) ?? null);
    this.mins = new Array<number>(count).fill(0);
    this.maxs = new Array<number>(count).fill(0);
    for (const { block, column, columnSpan, width: own } of [...cells].sort((a, b) => a.columnSpan - b.columnSpan)) {
      if (columnSpan === 1) {
        this.mins[column] = Math.max(this.mins[column], block.minWidth);
        this.maxs[column] = Math.max(this.maxs[column], block.maxWidth);
        this.lengths[column] ??= own;
        continue;
      }
      for (const [sizes, needed] of [[this.mins, block.minWidth], [this.maxs, block.maxWidth]] as const) {
        const missing = needed - this.getSize(sizes, column, columnSpan);
        if (missing > 0) addSpread(sizes, missing, range(column, columnSpan), this.maxs);
      }
    }
    this.sides = spacing * (count + 1) + frame.edges[1] + frame.edges[3];
    this.maxs = this.maxs.map((size, index) => Math.max(size, this.mins[index]));
    this.minWidth = sum(this.mins) + this.sides;
    this.maxWidth = this.getNaturalWidth() + this.sides;
    if (width && !width.isShare) this.minWidth = this.maxWidth = Math.max(this.minWidth, width.value);
  }

  /** The width at which nothing wraps and columns have their share of the table. */
  private getNaturalWidth(): number {
    const wanted = this.lengths.map((length, index) =>
      length && !length.isShare ? Math.max(this.mins[index], length.value) : this.maxs[index]);
    const shares = this.lengths.map((length) => (length?.isShare ? length.value : 0));
    const rest = 1 - sum(shares);
    const sizes = wanted.flatMap((size, index) => (shares[index] > 0 ? [size / shares[index]] : []));
    if (sizes.length && rest > 0.01) sizes.push(sum(wanted.filter((_, index) => shares[index] === 0)) / rest);
    return Math.max(sum(wanted), ...sizes);
  }

  private getWidth(available: number): number {
    return Math.max(resolve(this.look.width, available) ?? Math.min(this.maxWidth, available), this.minWidth);
  }

  private getColumns(space: number): number[] {
    const { mins, maxs, lengths } = this;
    const all = range(0, mins.length);
    const sizes = mins.map((low, index) => Math.max(low, resolve(lengths[index], space) ?? low));
    const free = space - sum(sizes);
    if (free < 0) {
      const more = sizes.map((size, index) => size - mins[index]);
      addSpread(sizes, Math.max(free, -sum(more)), all, more);
      return sizes;
    }
    const plain = all.filter((index) => !lengths[index]);
    if (!plain.length) {
      const fixed = all.filter((index) => !lengths[index]!.isShare);
      addSpread(sizes, free, fixed.length ? fixed : all, [...sizes]);
      return sizes;
    }
    const wanted = maxs.map((high, index) => high - mins[index]);
    const needed = Math.min(free, sum(plain.map((index) => wanted[index])));
    if (needed > 0) addSpread(sizes, needed, plain, wanted);
    addSpread(sizes, free - needed, plain, maxs);
    return sizes;
  }

  private getRows(columns: number[], available: number | null): number[] {
    const { rowHeights, spacing, frame } = this.look;
    const count = rowHeights.length;
    const sizes = new Array<number>(count).fill(0);
    const shares = new Array<number | null>(count).fill(null);
    const fixed = new Set<number>();
    for (const cell of [...this.cells].sort((a, b) => a.rowSpan - b.rowSpan)) {
      const { row, rowSpan } = cell;
      let height = cell.block.getHeight(this.getSize(columns, cell.column, cell.columnSpan));
      if (rowSpan > 1) {
        sizes[row + rowSpan - 1] += Math.max(height - this.getSize(sizes, row, rowSpan), 0);
        continue;
      }
      for (const length of [cell.height, rowHeights[row]]) {
        if (length?.isShare) {
          shares[row] = Math.max(shares[row] ?? 0, length.value);
        } else if (length) {
          height = Math.max(height, length.value);
          fixed.add(row);
        }
      }
      sizes[row] = Math.max(sizes[row], height);
    }
    const whole = (resolve(this.look.height, available) ?? 0) - spacing * (count + 1) - frame.edges[0] - frame.edges[2];
    const free = whole - sum(sizes);
    if (free <= 0) return sizes;
    // Rows with a share of the height come first, and the others take what is left
    const wanted = sizes.map((size, index) => Math.max((shares[index] ?? 0) * whole - size, 0));
    const given = Math.min(free, sum(wanted));
    const all = range(0, count);
    if (given > 0) addSpread(sizes, given, all, wanted);
    const plain = all.filter((index) => shares[index] === null && !fixed.has(index));
    addSpread(sizes, free - given, plain.length ? plain : all, [...sizes]);
    return sizes;
  }

  private getSize(sizes: number[], start: number, span: number): number {
    return sum(sizes.slice(start, start + span)) + this.look.spacing * (span - 1);
  }

  private layOut(width: number, available: number | null): [columns: number[], rows: number[]] {
    const key = `${width} ${available}`;
    let layout = this.layouts.get(key);
    if (!layout) {
      const columns = this.getColumns(this.getWidth(width) - this.sides);
      layout = [columns, this.getRows(columns, available)];
      this.layouts.set(key, layout);
    }
    return layout;
  }

  getHeight(width: number, available: number | null = null): number {
    const [, rows] = this.layOut(width, available);
    const { spacing, frame } = this.look;
    return sum(rows) + spacing * (rows.length + 1) + frame.edges[0] + frame.edges[2];
  }

  place(x: number, y: number, width: number, height: number, available: number | null, result: Label[]): void {
    const [columns, rows] = this.layOut(width, available);
    const { spacing, frame, share } = this.look;
    const own = sum(columns) + this.sides;
    x += Math.max(width - own, 0) * share;
    frame.place(x, y, own, height, null, result);
    [x, y] = [x + frame.edges[3], y + frame.edges[0]];
    const inner = sum(columns) + spacing * (columns.length + 1);
    for (const { block, row, column, rowSpan, columnSpan } of this.cells) {
      const left = sum(columns.slice(0, column)) + spacing * (column + 1);
      const size = this.getSize(columns, column, columnSpan);
      block.place(
        x + (this.look.isRtl ? inner - left - size : left), y + sum(rows.slice(0, row)) + spacing * (row + 1),
        size, this.getSize(rows, row, rowSpan), null, result,
      );
    }
  }
}

function readSpan(element: Element, name: string): number {
  const text = attribute(element, name).trim();
  return /^\d+$/.test(text) ? Math.min(Math.max(Number(text), 1), MAX_SPAN) : 1;
}

/** Where the content of a cell is: 0 for the top and 1 for the bottom. */
function getShare(element: Element, css: Css, fallback: number): number {
  const value = (css["vertical-align"] || attribute(element, "valign")).toLowerCase();
  return lookup({ top: 0, baseline: 0, middle: 0.5, bottom: 1 }, value) ?? fallback;
}

const childrenOf = (element: Element, ...names: string[]): Element[] =>
  Array.from(element.children).filter((child) => names.includes(child.localName));

/** Turns HTML into texts and tables. */
class Reader {
  private readonly isRtl: boolean;
  private readonly sides: number[];
  /** What HTML calls width is across the lines if these run downwards. */
  private readonly width: "width" | "height" = "width";
  private readonly height: "width" | "height" = "height";

  constructor(private readonly finish: (paragraphs: TextParagraph[]) => TextParagraph[], direction: string) {
    this.isRtl = direction === "rtl";
    this.sides = VERTICAL_SIDES[direction] ?? [0, 1, 2, 3];
    if (direction in VERTICAL_SIDES) [this.width, this.height] = ["height", "width"];
  }

  /** The sides of a box in the order that they have for its lines. */
  private order<T extends Sides | (Border | null)[]>(sides: T): T {
    return this.sides.map((index) => sides[index]) as T;
  }

  private readSize(element: Element, css: Css, name: "width" | "height", fontSize: number): Length | null {
    return readLength([css[name], attribute(element, name)], fontSize);
  }

  /** The format in an element, its CSS and its font size. */
  private enter(element: Element, outer: Format): [format: Format, css: Css, fontSize: number] {
    const [run, css, fontSize] = new ParagraphBuilder(outer.run).readStyle(element, outer.run);
    run.background = outer.run.background; // Boxes have a fill instead
    const tag = element.localName;
    const inner: Format = { ...outer, run };
    const given = (attribute(element, "align") || (tag === "center" ? "center" : "")).toLowerCase();
    let align = (css["text-align"] ?? "").toLowerCase();
    if (tag !== "table") {
      align ||= given;
      if (["div", "center", "td", "th", "tr", "p"].includes(tag)) {
        inner.tableShare = lookup({ left: 0, center: 0.5, right: 1 }, given) ?? inner.tableShare;
      }
    }
    inner.align = lookup(ALIGNMENTS, align) ?? outer.align;
    inner.lineSpacing = getLineSpacing(css["line-height"], fontSize) ?? outer.lineSpacing;
    const space = css["white-space"]?.toLowerCase();
    if (space !== undefined) inner.canWrap = space !== "nowrap" && space !== "pre";
    return [inner, css, fontSize];
  }

  /** The texts and tables in an element, from top to bottom. */
  readContent(element: Element, outer: Format): Item[] {
    const items: Item[] = [];
    let text = element.ownerDocument.createElement("div");
    const endText = () => {
      const block = create(TextParagraph, { align: outer.align, line_spacing: outer.lineSpacing });
      const builder = new ParagraphBuilder(outer.run, block);
      builder.walk(text, outer.run);
      if (builder.paragraphs.length) items.push(new Text(this.finish(builder.paragraphs), outer.canWrap));
      text = element.ownerDocument.createElement("div");
    };
    for (const node of element.childNodes) {
      const item = node instanceof Element ? this.readBox(node, outer) : null;
      if (item) {
        endText();
        items.push(item);
      } else {
        text.append(node.cloneNode(true));
      }
    }
    endText();
    return items;
  }

  /** An element that is more than text, or null. */
  private readBox(element: Element, outer: Format): Item | null {
    const tag = element.localName;
    if (tag === "table") return this.readTable(element, outer);
    const isContainer = element.getElementsByTagName("table").length > 0;
    if (!isContainer && !BLOCK_TAGS.has(tag)) return null;
    const [inner, css, fontSize] = this.enter(element, outer);
    const [padding, borders] = [this.order(readPadding(css, fontSize)), this.order(readBorders(css, fontSize))];
    const fill = BLOCK_TAGS.has(tag) ? readFill(element, css) : null;
    const margins = this.order(SIDES.map((side) => Math.max(
      side === "left" || side === "right" ? getMargin(css, side, fontSize) ?? 0
        : getBlockMargin(element.localName, css, side, fontSize), 0,
    )) as Sides);
    const hasBox = fill !== null || padding.some(Boolean) || borders.some(Boolean) || margins[1] > 0;
    if (!isContainer && ((tag !== "div" && tag !== "p") || !hasBox)) return null;
    const height = this.readSize(element, css, this.height, fontSize);
    const block = new Block(this.readContent(element, inner), { padding, borders, fill, height });
    return margins.some(Boolean) ? new Block([block], { padding: margins }) : block;
  }

  private readTable(element: Element, outer: Format): Item | null {
    const [table, css, fontSize] = this.enter(element, outer);
    table.tableShare = this.isRtl ? 1 : 0;
    const rank = (part: Element) => lookup({ thead: 0, tfoot: 2 }, part.localName) ?? 1;
    const parts = childrenOf(element, "thead", "tbody", "tfoot", "tr").sort((a, b) => rank(a) - rank(b));
    const rows = parts.flatMap((part): [Element, Format][] => {
      if (part.localName === "tr") return [[part, table]];
      const [inner] = this.enter(part, table);
      return childrenOf(part, "tr").map((row) => [row, inner]);
    });

    const isCollapsed = css["border-collapse"]?.toLowerCase() === "collapse";
    const spacing = readLength([css["border-spacing"]?.split(" ")[0], attribute(element, "cellspacing")], fontSize);
    const padding = readLength([attribute(element, "cellpadding")], fontSize);
    const line = parseLength(element.getAttribute("border") === "" ? "1" : attribute(element, "border"), fontSize) ?? 0;
    const color = parseColor(attribute(element, "bordercolor")) ??
      (isCollapsed ? table.run.font_color || "000000" : BORDER_COLOR);
    const cells: Cell[] = [];
    const rowHeights: (Length | null)[] = [];
    const taken = new Set<string>();
    for (const [row, [rowElement, outerFormat]] of rows.entries()) {
      const [style, rowCss, rowSize] = this.enter(rowElement, outerFormat);
      rowHeights.push(this.readSize(rowElement, rowCss, this.height, rowSize));
      const [rowFill, rowShare] = [readFill(rowElement, rowCss), getShare(rowElement, rowCss, 0.5)];
      let column = 0;
      for (const cell of childrenOf(rowElement, "td", "th")) {
        while (taken.has(`${row} ${column}`)) column++;
        const [inner, cellCss, size] = this.enter(cell, style);
        const rowSpan = Math.min(readSpan(cell, "rowspan"), rows.length - row);
        const columnSpan = readSpan(cell, "colspan");
        for (const r of range(row, rowSpan)) for (const c of range(column, columnSpan)) taken.add(`${r} ${c}`);
        const block = new Block(this.readContent(cell, inner), {
          padding: this.order(readPadding(cellCss, size, padding ? padding.value : CELL_PADDING)),
          borders: this.order(readBorders(cellCss, size, line > 0 ? [1, color, null] : null)),
          fill: readFill(cell, cellCss) ?? rowFill, share: getShare(cell, cellCss, rowShare), isCollapsed,
        });
        cells.push({
          block, row, column, rowSpan, columnSpan,
          width: this.readSize(cell, cellCss, this.width, size),
          height: this.readSize(cell, cellCss, this.height, size),
        });
        column += columnSpan;
      }
    }
    if (!cells.length) return null;
    const columns = new Map<number, Length>();
    const groups = childrenOf(element, "colgroup", "col");
    const definitions = groups.flatMap((group) => (group.localName === "col" ? [group] : childrenOf(group, "col")));
    for (const [index, column] of definitions.entries()) {
      const length = this.readSize(column, parseCss(attribute(column, "style")), this.width, fontSize);
      if (length) columns.set(index, length);
    }
    // If the cells have lines, these are the same as the ones of the table
    const hasLines = isCollapsed && cells.some(({ block }) => block.borders.some(Boolean));
    const borders = hasLines ? undefined : this.order(readBorders(css, fontSize, line > 0 ? [line, color, null] : null));
    const margins = [...(css.margin ?? "").split(/\s+/), css["margin-left"], css["margin-right"]];
    const share = lookup({ center: 0.5, right: 1 }, attribute(element, "align").toLowerCase()) ?? outer.tableShare;
    return new Table(cells, {
      rowHeights, columns, spacing: isCollapsed ? 0 : spacing ? spacing.value : CELL_SPACING,
      frame: new Block([], { padding: this.order(readPadding(css, fontSize)), borders, fill: readFill(element, css) }),
      width: this.readSize(element, css, this.width, fontSize),
      height: this.readSize(element, css, this.height, fontSize),
      share: margins.includes("auto") ? 0.5 : share, isRtl: this.isRtl,
    });
  }
}

/** Where the content of a label goes, and how. */
export interface HtmlArea {
  w: number;
  h: number;
  align: TextParagraph["align"];
  verticalAlign: Label["vertical_align"];
  wraps: boolean;
  /** Whether the content is as large as the area. Otherwise it is as large as needed. */
  fillsWidth: boolean;
  fillsHeight: boolean;
  direction: Label["direction"];
  /** Counterclockwise by 90 degrees. */
  isTurned: boolean;
  /** Of the whole content. */
  fill: string | null;
  border: Border | null;
}

/** Move what was placed as if lines ran from left to right to where it is if they run up or down. */
function turn(label: Label, { w: areaW, h: areaH, isTurned, direction }: HtmlArea): void {
  const { x, y, w, h, insets: [top, left, bottom, right] } = label;
  if (isTurned) {
    Object.assign(label, { x: y, y: areaH - x - w, insets: [right, top, left, bottom] });
  } else if (direction === "vertical-rl") {
    Object.assign(label, { x: areaW - y - h, y: x, insets: [left, bottom, right, top] });
  } else {
    Object.assign(label, { x: y, y: x, insets: [left, top, right, bottom] });
  }
  Object.assign(label, { w: h, h: w, vertical: isTurned });
}

/**
 * Place the content of an element in an area. The run is the format of what HTML does not format, and "finish"
 * is what to do with all paragraphs before they are measured.
 */
export function layOutHtml(
  root: Element, run: TextRun, area: HtmlArea, finish: (paragraphs: TextParagraph[]) => TextParagraph[],
): Label[] {
  const { align, verticalAlign, wraps, direction, isTurned, fill, border } = area;
  const isVertical = direction.startsWith("vertical") && !isTurned;
  const isRtl = direction === "rtl";
  const reader = new Reader(finish, isVertical || isRtl ? direction : "ltr");
  const format: Format = { run, align, lineSpacing: 1, canWrap: wraps, tableShare: isRtl ? 1 : 0 };
  const content = new Block(reader.readContent(root, format), { borders: [border, border, border, border], fill });
  // Along the lines and across them, as if they ran from left to right
  const [w, h] = isTurned || isVertical ? [area.h, area.w] : [area.w, area.h];
  let xShare = align === "left" ? 0 : align === "right" ? 1 : 0.5;
  let yShare = verticalAlign === "top" ? 0 : verticalAlign === "bottom" ? 1 : 0.5;
  let { fillsWidth, fillsHeight } = area;
  if (isVertical) {
    [fillsWidth, fillsHeight] = [fillsHeight, fillsWidth];
    [xShare, yShare] = [yShare, direction === "vertical-rl" ? 1 - xShare : xShare];
  }
  // draw.io makes labels that do not wrap as narrow as possible
  const own = wraps
    ? Math.max(Math.min(content.maxWidth, w), content.minWidth)
    : isVertical ? content.maxWidth : content.minWidth;
  const width = fillsWidth ? w : own;
  const height = fillsHeight ? h : content.getHeight(width);
  const result: Label[] = [];
  content.place((w - width) * xShare, (h - height) * yShare, width, height, fillsHeight ? h : null, result);
  for (const label of result) {
    if (isTurned || isVertical) turn(label, area);
    label.direction = direction;
  }
  return result;
}
