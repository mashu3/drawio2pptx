/**
 * Turns the tables of draw.io into tables of PowerPoint.
 *
 * draw.io draws a table as a box with rows and cells inside. Where a table of PowerPoint cannot do the same,
 * such as with connectors to single rows, it stays a group of shapes, and only gets the lines between its cells.
 */
import { lookup } from "../data/lookup";
import { shapeSize, type StyleValues } from "../data/shapes";
import { attribute } from "../dom";
import type { Outline } from "../geom/perimeter";
import {
  ConnectorElement, create, Style, TableCell, TableElement, type Element as ModelElement, type ShapeElement,
} from "../model/model";
import { parseColor } from "./color";
import { fitTableCell } from "./labels";

type Item = [cell: Element, elements: ModelElement[]];
type Slot = number | null;
type Line = Style | null;

/** Edges that are closer (px) are the same. */
const TOLERANCE = 0.5;

interface Row {
  shape: ShapeElement;
  style: StyleValues;
  /** Hides the lines of the table behind it. */
  isFilled: boolean;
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
}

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

function isOpaque({ style }: ShapeElement): boolean {
  return style.fill !== null && style.fill_opacity >= 1;
}

function titleArea(
  kind: Area["kind"], shape: ShapeElement, style: StyleValues, size: number, x: number, y: number, row: number,
): Area {
  const isLeft = style.horizontal === "0";
  return {
    kind, x, y, w: isLeft ? Math.min(size, shape.w) : shape.w, h: isLeft ? shape.h : Math.min(size, shape.h),
    shape, style, row,
  };
}

type Child = [shape: ShapeElement, outline: Outline];

function readTable(shape: ShapeElement, { style }: Outline, childrenOf: (id: string | null) => Child[]): Table {
  const table: Table = { shape, style, rows: [], areas: [] };
  const size = shapeSize("table", style, "startSize");
  if (size > 0) table.areas.push(titleArea("title", shape, style, size, 0, 0, -1));
  childrenOf(shape.id).forEach(([row, outline], index) => {
    table.rows.push({ shape: row, style: outline.style, isFilled: isOpaque(row) });
    const width = outline.shapeType === "tablerow" ? shapeSize("tablerow", outline.style, "startSize") : 0;
    if (width > 0) {
      table.areas.push(titleArea("row-title", row, outline.style, width, row.x - shape.x, row.y - shape.y, index));
    }
    for (const [cell, { style: cellStyle }] of childrenOf(row.id)) {
      const { w, h } = cell;
      table.areas.push({
        kind: "cell", x: cell.x - shape.x, y: cell.y - shape.y, w, h, shape: cell, style: cellStyle, row: index,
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
    if (areas.length === 2 && areas.every(({ shape, row }) => isOpaque(shape) || table.rows[row].isFilled)) {
      return null; // Hidden behind the fill
    }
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

/** Add the lines that rows and cells have themselves. They are in front of the ones of the table. */
function addOwnLines(table: Table, { xs, ys, across, down }: Grid): void {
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

  table.rows.forEach(({ shape, style }, index) => {
    surround(shape.x - table.shape.x, shape.y - table.shape.y, shape, style);
    for (const area of table.areas) {
      if (area.kind === "cell" && area.row === index) surround(area.x, area.y, area.shape, area.style);
    }
  });
}

/** Whether a shape is a box that a cell of a table can look like. */
function isPlain({ preset, transform, picture, link, style, label, texts }: ShapeElement): boolean {
  return (
    preset === "rect" && !transform.rotation && !transform.flip_h && !transform.flip_v && !picture && link === null &&
    style.gradient_color === null && style.fill_pattern === null && style.shadow === null &&
    !texts.length && (!label || (label.inside && label.border === null))
  );
}

/** Color and opacity of what is behind the text of an area. */
function findFill(table: Table, area: Area): [fill: string | null, opacity: number] {
  const { style, header } = table.shape;
  if (area.kind === "title") return [style.fill, style.fill_opacity];
  for (const owner of [area.shape, table.rows[area.row].shape]) {
    if (owner.style.fill) return [owner.style.fill, owner.style.fill_opacity];
  }
  if (area.kind === "cell") {
    const siblings = table.areas.filter(({ kind, row }) => kind === "cell" && row === area.row);
    for (const [name, index] of [["Row", area.row], ["Column", siblings.indexOf(area)]] as const) {
      const color = parseColor(lookup(table.style, `${index % 2 ? "even" : "odd"}${name}Color`));
      if (color) return [color, style.fill_opacity];
    }
  }
  return [header ? header.body_fill : style.fill, style.fill_opacity];
}

/** Return the table for PowerPoint, or null if it cannot show the content. */
function buildTable(table: Table, grid: Grid): TableElement | null {
  addOwnLines(table, grid);
  const { shape } = table;
  const { slots, across, down } = grid;
  const sizes = (edges: number[]) => edges.slice(1).map((edge, index) => edge - edges[index]);
  const cells: TableCell[] = [];
  for (const [index, area] of table.areas.entries()) {
    const own = slots.flatMap((columns, row) => columns.flatMap((slot, column) => (slot === index ? [[row, column]] : [])));
    if (!own.length) return null;
    const [[top, left], [bottom, right]] = [own[0], own[own.length - 1]];
    let { label } = area.shape;
    if (label) {
      label = fitTableCell(label, shape.x + area.x - area.shape.x, shape.y + area.y - area.shape.y, area.w, area.h);
      if (!label) return null;
    }
    const [fill, opacity] = findFill(table, area);
    cells.push(create(TableCell, {
      row: top, column: left, row_span: bottom - top + 1, column_span: right - left + 1,
      fill, fill_opacity: opacity, label,
      top: across[top][left], left: down[top][left], bottom: across[bottom + 1][left], right: down[top][right + 1],
    }));
  }
  return create(TableElement, {
    id: shape.id, x: shape.x, y: shape.y, columns: sizes(grid.xs), rows: sizes(grid.ys), cells,
  });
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
 * The items are the cells that are drawn, and what is drawn for them.
 */
export function convertTables(items: Item[], cells: Element[], outlines: Map<string | null, Outline>): Item[] {
  const idOf = (cell: Element) => cell.getAttribute("id");
  const parents = new Map(cells.map((cell) => [idOf(cell), cell.getAttribute("parent")]));
  const shapes = new Map(items.filter(([, [first]]) => first.type === "shape").map(([cell, drawn]) => [idOf(cell), drawn]));
  const shapeOf = (id: string | null) => shapes.get(id)![0] as ShapeElement;
  const typeOf = (id: string | null) => outlines.get(id)!.shapeType;
  const edges = cells.filter((cell) => attribute(cell, "edge") === "1");
  /** What needs a shape of its own: the ends of connectors, and cells with a description. */
  const single = new Set([
    ...edges.flatMap((cell) => [cell.getAttribute("source"), cell.getAttribute("target")]),
    ...cells.filter((cell) => attribute(cell, "tooltip")).map(idOf),
  ]);
  const contents = new Map<string | null, (string | null)[]>();
  for (const [cell] of items) {
    const parent = cell.getAttribute("parent");
    if (!contents.has(parent)) contents.set(parent, []);
    contents.get(parent)!.push(idOf(cell));
  }
  const contentsOf = (id: string | null) => contents.get(id) ?? [];
  const shapesIn = (id: string | null) => contentsOf(id).filter((child) => shapes.has(child));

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
    if (!grid) continue;
    const lines = joinLines(grid, table);
    let ancestor = parents.get(id) ?? null;
    while (ancestor !== null && !shapes.has(ancestor)) ancestor = parents.get(ancestor) ?? null;
    const members = [...rows, ...inner];
    const isSimple =
      ancestor === null && // PowerPoint has no tables inside groups
      !members.some((name) => single.has(name)) &&
      [id, ...rows].every((name) => contentsOf(name).every((child) => shapes.has(child))) &&
      !inner.some((name) => contentsOf(name).length) &&
      [id, ...members].every((name) => shapes.get(name)!.length === 1 && isPlain(shapeOf(name))) &&
      !shapeOf(id).parts.length && !members.some((name) => outlines.get(name)!.style.glass === "1") &&
      rows.every((name) => ["tablerow", "partialrectangle"].includes(typeOf(name))) &&
      inner.every((name) => ["partialrectangle", "rectangle", ""].includes(typeOf(name)));
    const element = isSimple ? buildTable(table, grid) : null;
    if (element) {
      replaced.set(id, element);
      for (const name of members) removed.add(name);
    } else {
      drawn.push(...lines);
    }
  }
  return items
    .filter(([cell]) => !removed.has(idOf(cell)))
    .map(([cell, drawn]): Item => {
      const element = replaced.get(idOf(cell));
      return [cell, element ? [element] : drawn];
    });
}
