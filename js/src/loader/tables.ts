/**
 * Turns the tables of draw.io into tables of PowerPoint.
 *
 * draw.io draws a table as a box with rows and cells inside. Where a table of PowerPoint cannot do the same,
 * such as with connectors to single rows, it stays a group of shapes, and only gets the lines between its cells.
 * Cells that cannot be cells of PowerPoint, such as icons, stay shapes in front of an empty cell.
 */
import { lookup } from "../data/lookup";
import { shapeSize, type StyleValues } from "../data/shapes";
import { attribute } from "../dom";
import type { Outline } from "../geom/perimeter";
import {
  ConnectorElement, create, SHAPE_FILL, SHAPE_STROKE, ShapeElement, Style, TableCell, TableElement, VectorPart,
  type Element as ModelElement,
} from "../model/model";
import { parseColor } from "./color";
import { cornerBox } from "./frames";
import { fitTableCell } from "./labels";

type Item = [cell: Element, elements: ModelElement[]];
type Slot = number | null;
type Line = Style | null;
type Ids = Set<string | null>;

/** Edges that are closer (px) are the same. */
const TOLERANCE = 0.5;

interface Row {
  shape: ShapeElement;
  style: StyleValues;
  /** Has the fill of the row, whose cells then have another one. */
  title: Area | null;
  /** Behind the cells. */
  fill: Style;
}

/** The title of a table or row, or a cell. The position is relative to the table. */
interface Area {
  kind: "title" | "row-title" | "cell";
  x: number;
  y: number;
  w: number;
  h: number;
  shape: ShapeElement;
  style: StyleValues;
  row: number;
  /** Draws the lines between it and the others itself if it has a fill. */
  hasGridLines: boolean;
}

/** A line of a row or cell, with its start and end. */
type GridLine = [line: Style, x0: number, y0: number, x1: number, y1: number];

interface Table {
  shape: ShapeElement;
  style: StyleValues;
  rows: Row[];
  areas: Area[];
}

/** The areas in columns and rows. The lines are above and left of each slot, and at the end. */
interface Grid {
  xs: number[];
  ys: number[];
  /** Index of the area, by row and column. */
  slots: Slot[][];
  /** Horizontal lines, by row and column. */
  across: Line[][];
  /** Vertical lines, by row and column. */
  down: Line[][];
}

function range(start: number, end: number): number[] {
  return Array.from({ length: Math.max(end - start, 0) }, (_, index) => start + index);
}

function matrix<T>(rows: number, columns: number, value: T): T[][] {
  return range(0, rows).map(() => Array<T>(columns).fill(value));
}

/** The line of a style without its fill. */
function lineOf(style: Style): Line {
  if (style.stroke === null || style.stroke_width <= 0) return null;
  return create(Style, {
    stroke: style.stroke, stroke_width: style.stroke_width, stroke_opacity: style.stroke_opacity,
    dash: style.dash, dash_pattern: style.dash_pattern, line_cap: style.line_cap,
  });
}

function isOpaque({ fill, fill_opacity }: Style): boolean {
  return fill !== null && fill_opacity >= 1;
}

function titleArea(
  kind: Area["kind"], shape: ShapeElement, style: StyleValues, size: number, x: number, y: number, row: number,
): Area {
  const isLeft = style.horizontal === "0";
  return {
    kind, x, y, w: isLeft ? Math.min(size, shape.w) : shape.w, h: isLeft ? shape.h : Math.min(size, shape.h),
    shape, style, row, hasGridLines: false,
  };
}

type Child = [shape: ShapeElement, outline: Outline];

function readTable(shape: ShapeElement, { style }: Outline, childrenOf: (id: string | null) => Child[]): Table {
  const table: Table = { shape, style, rows: [], areas: [] };
  const size = shapeSize("table", style, "startSize");
  if (size > 0) table.areas.push(titleArea("title", shape, style, size, 0, 0, -1));
  childrenOf(shape.id).forEach(([row, outline], index) => {
    const width = outline.shapeType === "tablerow" ? shapeSize("tablerow", outline.style, "startSize") : 0;
    let title: Area | null = null;
    let fill = fillOf(row.style);
    if (width > 0) {
      title = titleArea("row-title", row, outline.style, width, row.x - shape.x, row.y - shape.y, index);
      table.areas.push(title);
      const { fill_opacity } = row.style;
      fill = create(Style, { fill: parseColor(outline.style.swimlaneFillColor), fill_opacity });
    }
    table.rows.push({ shape: row, style: outline.style, title, fill });
    for (const [cell, { style: cellStyle, shapeType }] of childrenOf(row.id)) {
      const { w, h } = cell;
      table.areas.push({
        kind: "cell", x: cell.x - shape.x, y: cell.y - shape.y, w, h, shape: cell, style: cellStyle, row: index,
        hasGridLines: shapeType === "partialrectangle",
      });
    }
  });
  return table;
}

function joinClose(values: number[]): number[] {
  const result: number[] = [];
  for (const value of [...values].sort((a, b) => a - b)) {
    if (!result.length || value - result[result.length - 1] > TOLERANCE) result.push(value);
  }
  return result;
}

function find(values: number[], value: number): number {
  const distances = values.map((other) => Math.abs(other - value));
  return distances.indexOf(Math.min(...distances));
}

/** Return the grid of a table with its lines, or null if areas overlap or stick out. */
function makeGrid(table: Table): Grid | null {
  const { areas, shape: { w, h } } = table;
  const xs = joinClose([0, w, ...areas.flatMap((area) => [area.x, area.x + area.w])]);
  const ys = joinClose([0, h, ...areas.flatMap((area) => [area.y, area.y + area.h])]);
  if (
    Math.min(xs[0], ys[0]) < -TOLERANCE || xs[xs.length - 1] > w + TOLERANCE || ys[ys.length - 1] > h + TOLERANCE
  ) return null;
  const [rows, columns] = [ys.length - 1, xs.length - 1];
  const slots = matrix<Slot>(rows, columns, null);
  for (const [index, area] of areas.entries()) {
    for (const row of range(find(ys, area.y), find(ys, area.y + area.h))) {
      for (const column of range(find(xs, area.x), find(xs, area.x + area.w))) {
        if (slots[row][column] !== null) return null;
        slots[row][column] = index;
      }
    }
  }
  const grid: Grid = {
    xs, ys, slots, across: matrix<Line>(rows + 1, columns, null), down: matrix<Line>(rows, columns + 1, null),
  };
  addTableLines(table, grid);
  return grid;
}

/** Add the lines that belong to the table itself, and those next to the titles. */
function addTableLines(table: Table, { slots, across, down }: Grid): void {
  const line = lineOf(table.shape.style);
  const [rows, columns] = [slots.length, slots[0].length];

  const between = (first: Slot, second: Slot, key: "rowLines" | "columnLines"): Line => {
    if (first === second) return null;
    const areas = [first, second].flatMap((index) => (index === null ? [] : [table.areas[index]]));
    if (areas.some(({ kind }) => kind === "title")) return table.style.swimlaneLine === "0" ? null : line;
    const title = areas.find(({ kind }) => kind === "row-title");
    if (key === "columnLines" && title) {
      return title.style.swimlaneLine === "0" ? null : lineOf(title.shape.style);
    }
    const isHidden = ({ shape, row, kind }: Area) =>
      isOpaque(shape.style) || (kind === "cell" && isOpaque(table.rows[row].fill));
    if (areas.length === 2 && areas.every(isHidden)) return null; // Behind the fill
    return table.style[key] === "0" ? null : line;
  };

  for (const column of range(0, columns)) {
    for (const row of range(0, rows + 1)) {
      const isOutside = row === 0 || row === rows;
      across[row][column] = isOutside ? line : between(slots[row - 1][column], slots[row][column], "rowLines");
    }
  }
  for (const row of range(0, rows)) {
    for (const column of range(0, columns + 1)) {
      const isOutside = column === 0 || column === columns;
      down[row][column] = isOutside ? line : between(slots[row][column - 1], slots[row][column], "columnLines");
    }
  }
}

/**
 * The lines that a row or cell with a fill draws between it and the others, in its own color. They hide the ones
 * of the table. The area of a row is only its title if it has one.
 */
function findGridLines(table: Table, area: Area, isRow: boolean): GridLine[] {
  const { shape: { style }, row, x: x0, y: y0 } = area;
  const line = lineOf(style);
  const hasFill = style.fill !== null || (isRow && table.rows[row].fill.fill !== null);
  if (!line || !hasFill) return [];
  Object.assign(line, { dash: null, dash_pattern: [] });
  const [x1, y1] = [x0 + area.w, y0 + area.h];
  const result: GridLine[] = [];
  if (table.style.rowLines !== "0") {
    if (row > 0) result.push([line, x0, y0, x1, y0]);
    if (row < table.rows.length - 1) result.push([line, x0, y1, x1, y1]);
  }
  if (!isRow && table.style.columnLines !== "0") {
    const cells = table.areas.filter((other) => other.kind === "cell" && other.row === row);
    if (area !== cells[0]) result.push([line, x0, y0, x0, y1]);
    if (area !== cells[cells.length - 1]) result.push([line, x1, y0, x1, y1]);
  }
  return result;
}

function gridLinesOfRow(table: Table, index: number): GridLine[] {
  const { shape, style, title } = table.rows[index];
  const { x, y, w, h } = shape;
  const area = title ?? {
    kind: "cell", x: x - table.shape.x, y: y - table.shape.y, w, h, shape, style, row: index, hasGridLines: true,
  };
  return findGridLines(table, area, true);
}

/** Add the lines that rows and boxes in cells have themselves. They are in front of the ones of the table. */
function addOwnLines(table: Table, { xs, ys, across, down }: Grid, boxes: Ids): void {
  const surround = (x: number, y: number, shape: ShapeElement, style: StyleValues) => {
    const line = lineOf(shape.style);
    if (!line) return;
    const [left, right] = [find(xs, x), find(xs, x + shape.w)];
    const [top, bottom] = [find(ys, y), find(ys, y + shape.h)];
    for (const [side, row] of [["top", top], ["bottom", bottom]] as const) {
      if (style[side] !== "0") across[row].fill(line, left, right);
    }
    for (const [side, column] of [["left", left], ["right", right]] as const) {
      if (style[side] !== "0") for (const row of range(top, bottom)) down[row][column] = line;
    }
  };

  const draw = (lines: GridLine[]) => {
    for (const [line, x0, y0, x1, y1] of lines) {
      const [left, right, top, bottom] = [find(xs, x0), find(xs, x1), find(ys, y0), find(ys, y1)];
      const isClear = line.stroke_opacity < 1; // The one behind it stays visible
      for (const column of range(left, right)) across[top][column] = (isClear && across[top][column]) || line;
      for (const row of range(top, bottom)) down[row][left] = (isClear && down[row][left]) || line;
    }
  };

  table.rows.forEach(({ shape, style }, index) => {
    surround(shape.x - table.shape.x, shape.y - table.shape.y, shape, style);
    draw(gridLinesOfRow(table, index));
    for (const area of table.areas) {
      if (area.kind === "cell" && area.row === index && boxes.has(area.shape.id)) {
        surround(area.x, area.y, area.shape, area.style);
        if (area.hasGridLines) draw(findGridLines(table, area, false));
      }
    }
  });
}

/** Whether a shape without its text is a box that a cell of a table can look like. */
function isBox({ preset, transform, picture, parts }: ShapeElement, outline: Outline, types: string[]): boolean {
  const { shapeType, style } = outline;
  return (
    types.includes(shapeType) && style.glass !== "1" && preset === "rect" &&
    !transform.rotation && !transform.flip_h && !transform.flip_v && !picture &&
    (!parts.length || shapeType === "tablerow" || shapeType === "partialrectangle") // Those are only its lines
  );
}

function hasPlainFill({ style }: ShapeElement): boolean {
  return style.gradient_color === null && style.fill_pattern === null;
}

/** Whether a cell of a table can have the text of a shape. */
function hasPlainText({ link, texts, label }: ShapeElement): boolean {
  return link === null && !texts.length && (!label || (label.inside && label.border === null));
}

/** The fill of a style without its line. */
function fillOf({ fill, gradient_color, gradient_direction, fill_pattern, fill_opacity }: Style): Style {
  return create(Style, { fill, gradient_color, gradient_direction, fill_pattern, fill_opacity });
}

function isPlain({ gradient_color, fill_pattern }: Style): boolean {
  return gradient_color === null && fill_pattern === null;
}

/** The fill that looks like one in front of another. Both have a single color. */
function mix(front: Style, back: Style): Style {
  const share = back.fill_opacity * (1 - front.fill_opacity);
  const opacity = front.fill_opacity + share;
  if (opacity <= 0) return front;
  const channel = (style: Style, index: number) => parseInt(style.fill!.slice(index, index + 2), 16);
  const fill = [0, 2, 4].map((index) => {
    const value = (channel(front, index) * front.fill_opacity + channel(back, index) * share) / opacity;
    return Math.floor(value + 0.5).toString(16).padStart(2, "0").toUpperCase();
  }).join("");
  return create(Style, { fill, fill_opacity: opacity });
}

/** What is behind the text of an area. A cell of PowerPoint has one fill, so it gets the mix of all. */
function findFill(table: Table, area: Area, boxes: Ids): Style {
  if (area.kind === "title") return fillOf(table.shape.style);
  let [front, ...others] = findFills(table, area, boxes);
  for (const back of others) {
    if (front.fill_opacity >= 1 || !isPlain(front) || !isPlain(back)) break;
    front = mix(front, back);
  }
  return front;
}

/** The fills behind the text of an area, from the front. */
function findFills(table: Table, area: Area, boxes: Ids): Style[] {
  const { style, header } = table.shape;
  const owners = area.kind === "row-title" || boxes.has(area.shape.id) ? [fillOf(area.shape.style)] : [];
  if (area.kind === "cell") owners.push(table.rows[area.row].fill);
  const fills = owners.filter((owner) => owner.fill);
  const { fill_opacity } = style;
  const stripes = [stripeColor(table, "Row", area.row)];
  if (area.kind === "cell") {
    const columns = table.areas.filter(({ kind, row }) => kind === "cell" && row === 0);
    const column = Math.max(columns.filter(({ x }) => x <= area.x + TOLERANCE).length - 1, 0);
    stripes.push(stripeColor(table, "Column", column));
  }
  for (const color of stripes) if (color) fills.push(create(Style, { fill: color, fill_opacity }));
  const fill = header ? header.body_fill : style.fill;
  if (fill || !fills.length) fills.push(create(Style, { fill, fill_opacity }));
  return fills;
}

/** The color of all rows or columns with an even or odd number. The first one is odd. */
function stripeColor(table: Table, name: "Row" | "Column", index: number): string | null {
  return parseColor(lookup(table.style, `${index % 2 ? "even" : "odd"}${name}Color`));
}

/** The colors of rows and columns, for tables that stay shapes. */
function makeStripes(table: Table): ShapeElement[] {
  const { id, x: tableX, y: tableY, w: width, h: height, preset, adjustments, style: { fill_opacity } } = table.shape;
  const title = table.areas.find(({ kind }) => kind === "title");
  const isLeft = table.style.horizontal === "0";
  const [left, top] = [title && isLeft ? title.w : 0, title && !isLeft ? title.h : 0];
  const columns = table.areas.filter(({ kind, row }) => kind === "cell" && row === 0);
  const boxes = [
    ...columns.map(({ x, w }, index) => [stripeColor(table, "Column", index), x, top, w, height - top] as const),
    ...table.rows.map(({ shape: { y, h } }, index) =>
      [stripeColor(table, "Row", index), left, y - tableY, width - left, h] as const),
  ];
  const r = preset === "roundRect" ? adjustments[0] * Math.min(width, height) : 0;
  const parts = boxes.filter(([color, , , w, h]) => color && w > 0 && h > 0).map(([fill, x, y, w, h]) =>
    create(VectorPart, { commands: cornerBox(x, y, w, h, width, height, r), fill }));
  if (!parts.length) return [];
  return [create(ShapeElement, {
    id: `${id}-stripes`, x: tableX, y: tableY, w: width, h: height, parts, style: create(Style, { fill_opacity }),
  })];
}

/**
 * Return the table for PowerPoint with the ids of the cells whose text is in it, or null if this is not possible.
 *
 * Cells that are no boxes stay shapes. The text of plain boxes can be in the table.
 */
function buildTable(table: Table, grid: Grid, boxes: Ids, plain: Ids): [element: TableElement, done: Ids] | null {
  addOwnLines(table, grid, boxes);
  const { shape } = table;
  const { slots, across, down } = grid;
  const sizes = (edges: number[]) => edges.slice(1).map((edge, index) => edge - edges[index]);
  const cells: TableCell[] = [];
  const done: Ids = new Set();
  for (const [index, area] of table.areas.entries()) {
    const own = slots.flatMap((columns, row) => columns.flatMap((slot, column) => (slot === index ? [[row, column]] : [])));
    if (!own.length) return null;
    const [[top, left], [bottom, right]] = [own[0], own[own.length - 1]];
    const { id, x, y, label: text } = area.shape;
    const isCell = area.kind === "cell";
    let label = !isCell || plain.has(id) ? text : null;
    if (label) {
      label = fitTableCell(label, shape.x + area.x - x, shape.y + area.y - y, area.w, area.h);
      if (!label && !isCell) return null;
    }
    if (isCell && plain.has(id) && (label || !text)) done.add(id);
    cells.push(create(TableCell, {
      row: top, column: left, row_span: bottom - top + 1, column_span: right - left + 1,
      style: findFill(table, area, boxes), label,
      top: across[top][left], left: down[top][left], bottom: across[bottom + 1][left], right: down[top][right + 1],
    }));
  }
  return [create(TableElement, {
    id: shape.id, x: shape.x, y: shape.y, columns: sizes(grid.xs), rows: sizes(grid.ys), cells,
    shadow: shape.style.shadow,
  }), done];
}

/** Give the title and the cells of a row their own fills, for tables that stay shapes. */
function splitRow({ title, shape, fill: { fill: bodyFill } }: Row): void {
  const { w, h, style: { fill, stroke_width } } = shape;
  if (!title || (fill === null && bodyFill === null)) return;
  const box = (x: number, y: number, width: number, height: number) => cornerBox(x, y, width, height, 0, 0, 0);
  const lines = shape.parts.length
    ? shape.parts.filter((part) => part.stroke).map((part) => create(VectorPart, { ...part, fill: null }))
    : [create(VectorPart, { commands: box(0, 0, w, h), stroke: SHAPE_STROKE, stroke_width })];
  const [x, y] = title.h < h ? [0, title.h] : [title.w, 0];
  const boxes = [
    [0, 0, title.w, title.h, fill && SHAPE_FILL], [x, y, w - x, h - y, bodyFill],
  ] as const;
  shape.parts = [
    ...boxes.filter(([, , width, height, color]) => color && width > 0 && height > 0)
      .map(([left, top, width, height, color]) => create(VectorPart, { commands: box(left, top, width, height), fill: color })),
    ...lines,
  ];
}

/** The lines between cells, for tables that stay shapes. All others belong to one of the shapes. */
function joinLines({ xs, ys, slots, across, down }: Grid, table: Table): ConnectorElement[] {
  const isInside = (first: Slot, second: Slot) =>
    first !== second && [first, second].every((index) => index === null || table.areas[index].kind !== "title");
  const runs: { line: Style; x0: number; y0: number; x1: number; y1: number }[] = [];
  const add = (line: Style, x0: number, y0: number, x1: number, y1: number) => {
    const last = runs[runs.length - 1];
    const follows = last && last.x1 === x0 && last.y1 === y0 && (last.x0 === x1 || last.y0 === y1) &&
      JSON.stringify(last.line) === JSON.stringify(line);
    if (follows) Object.assign(last, { x1, y1 });
    else runs.push({ line, x0, y0, x1, y1 });
  };

  for (const row of range(1, slots.length)) {
    for (const column of range(0, slots[0].length)) {
      const line = across[row][column];
      if (line && isInside(slots[row - 1][column], slots[row][column])) {
        add(line, xs[column], ys[row], xs[column + 1], ys[row]);
      }
    }
  }
  for (const column of range(1, slots[0].length)) {
    for (const row of range(0, slots.length)) {
      const line = down[row][column];
      if (line && isInside(slots[row][column - 1], slots[row][column])) {
        add(line, xs[column], ys[row], xs[column], ys[row + 1]);
      }
    }
  }
  const { x, y } = table.shape;
  return runs.map(({ line, x0, y0, x1, y1 }) =>
    create(ConnectorElement, { points: [[x + x0, y + y0], [x + x1, y + y1]], style: line }));
}

/**
 * Replace the shapes of tables by tables of PowerPoint. Other tables get the lines between their cells.
 *
 * The items are the cells that are drawn, from back to front, and what is drawn for them.
 */
export function convertTables(items: Item[], cells: Element[], outlines: Map<string | null, Outline>): Item[] {
  const idOf = (cell: Element) => cell.getAttribute("id");
  const parents = new Map(cells.map((cell) => [idOf(cell), cell.getAttribute("parent")]));
  const shapes = new Map(
    items.filter(([cell, [first]]) => idOf(cell) && first.type === "shape").map(([cell, drawn]) => [idOf(cell), drawn]),
  );
  const shapeOf = (id: string | null) => shapes.get(id)![0] as ShapeElement;
  const edges = cells.filter((cell) => attribute(cell, "edge") === "1");
  const linked = new Set(edges.flatMap((cell) => [cell.getAttribute("source"), cell.getAttribute("target")]));
  const hasTooltip = new Set(cells.filter((cell) => attribute(cell, "tooltip")).map(idOf));
  const contents = new Map<string | null, (string | null)[]>();
  for (const [cell] of items) {
    const parent = cell.getAttribute("parent");
    if (!contents.has(parent)) contents.set(parent, []);
    contents.get(parent)!.push(idOf(cell));
  }
  const contentsOf = (id: string | null) => contents.get(id) ?? [];
  const shapesIn = (id: string | null) => contentsOf(id).filter((child) => shapes.has(child));
  const positions = new Map(items.map(([cell], index) => [idOf(cell), index]));
  /** The shapes that a cell is in, from the inside. */
  const containersOf = (id: string | null) => {
    const result: string[] = [];
    const seen = new Set<string>();
    for (let name = parents.get(id) ?? null; name !== null && !seen.has(name); name = parents.get(name) ?? null) {
      seen.add(name);
      if (shapes.has(name)) result.push(name);
    }
    return result;
  };
  /** Whether something else in the same container is in front of a table, which will be in front of them all. */
  const isCovered = (id: string | null) => {
    const containers = containersOf(id);
    if (!containers.length) return false;
    const table = shapeOf(id);
    return [...shapes.keys()].some((name) => {
      if (positions.get(name)! <= positions.get(id)!) return false;
      const others = [name, ...containersOf(name)];
      if (!others.includes(containers[containers.length - 1]) || others.includes(id)) return false;
      const { x, y, w, h } = shapeOf(name);
      return x < table.x + table.w && table.x < x + w && y < table.y + table.h && table.y < y + h;
    });
  };

  const replaced = new Map<string | null, TableElement>();
  const removed = new Set<string | null>();
  for (const [id, drawn] of shapes) {
    const outline = outlines.get(id);
    if (outline?.shapeType !== "table" || outline.style.childLayout !== "tableLayout") continue;
    const rows = shapesIn(id);
    const inner = rows.flatMap(shapesIn);
    if (!inner.length) continue;
    const table = readTable(shapeOf(id), outline, (parent) =>
      shapesIn(parent).map((child): Child => [shapeOf(child), outlines.get(child)!]));
    const grid = makeGrid(table);
    const stripes = makeStripes(table);
    if (!grid) {
      drawn.push(...stripes);
      continue;
    }
    const lines = joinLines(grid, table);
    const isBoxOf = (name: string | null, types: string[]) =>
      shapes.get(name)!.length === 1 && isBox(shapeOf(name), outlines.get(name)!, types);
    const boxes = new Set(inner.filter((name) =>
      isBoxOf(name, ["partialrectangle", "rectangle", ""]) && !shapeOf(name).style.shadow));
    const plain = new Set([...boxes].filter((name) => hasPlainText(shapeOf(name)) && !hasTooltip.has(name)));
    const isTable = (count: number) => 2 * count >= inner.length;
    const isSimple =
      // Rows of PowerPoint are no objects of their own
      ![...rows, ...inner].some((name) => linked.has(name)) && !rows.some((name) => hasTooltip.has(name)) &&
      isBoxOf(id, ["table"]) && rows.every((name) => isBoxOf(name, ["tablerow", "partialrectangle"])) &&
      [id, ...rows].map(shapeOf).every((shape) => hasPlainText(shape) && hasPlainFill(shape)) &&
      !rows.some((name) => shapeOf(name).style.shadow) &&
      // Mostly a table, and not lanes for other shapes
      isTable([...plain].filter((name) => !contentsOf(name).length).length) && !isCovered(id);
    const built = isSimple ? buildTable(table, grid, boxes, plain) : null;
    if (built && isTable(built[1].size)) {
      const [element, done] = built;
      replaced.set(id, element);
      for (const name of [...rows, ...done]) removed.add(name);
      for (const name of boxes) {
        // The table draws the box, and the shape has the text
        if (!done.has(name)) Object.assign(shapeOf(name), { style: new Style(), parts: [] });
      }
    } else {
      drawn.push(...stripes, ...lines);
      const { x, y } = table.shape;
      // The last one at the same place hides the others, unless it is clear
      const front = new Map<string, [name: string | null, line: GridLine]>();
      const draw = (name: string | null, own: GridLine[]) => {
        for (const line of own) front.set(JSON.stringify([line.slice(1), line[0].stroke_opacity < 1]), [name, line]);
      };
      table.rows.forEach((row, index) => {
        splitRow(row);
        draw(row.shape.id, gridLinesOfRow(table, index));
        for (const area of table.areas) {
          if (area.hasGridLines && area.row === index) draw(area.shape.id, findGridLines(table, area, false));
        }
      });
      for (const [name, [style, x0, y0, x1, y1]] of front.values()) {
        const points: ConnectorElement["points"] = [[x + x0, y + y0], [x + x1, y + y1]];
        shapes.get(name)!.push(create(ConnectorElement, { points, style }));
      }
    }
  }
  return items
    .filter(([cell]) => !removed.has(idOf(cell)))
    .map(([cell, drawn]): Item => {
      const element = replaced.get(idOf(cell));
      return [cell, element ? [element] : drawn];
    });
}
