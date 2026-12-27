/** Where the cells of a page are, and the order they are drawn in. */
import { attribute, findAll, findChildren, findFirst } from "../dom";
import type { Point } from "../geom/polyline";
import { parseNumber } from "../numbers";

/** Positions and sizes (px) that are larger are broken. PowerPoint cannot open files with much larger ones. */
const MAX_LENGTH = 100000;

/** Make positions and sizes in a broken diagram usable, and take cells that contain themselves out of each other. */
export function repairGeometry(page: Element): void {
  for (const element of [...findAll(page, "mxGeometry"), ...findAll(page, "mxPoint")]) {
    for (const name of ["x", "y", "width", "height"]) {
      // Positions that are parts of the size of something else would become much larger
      const isPart = attribute(element, "relative") === "1" && (name === "x" || name === "y");
      const limit = isPart ? MAX_LENGTH / 10 : MAX_LENGTH;
      const value = parseNumber(element.getAttribute(name) || "0");
      if (value === null) element.removeAttribute(name);
      else if (Math.abs(value) > limit) element.setAttribute(name, String(Math.sign(value) * limit));
    }
  }
  const cells = new Map<string | null, Element>();
  for (const cell of findAll(page, "mxCell")) {
    const id = cell.getAttribute("id");
    if (!cells.has(id)) cells.set(id, cell);
  }
  const done = new Set<string | null>();
  for (const first of cells.keys()) {
    const path: (string | null)[] = [];
    let id = first;
    while (cells.has(id) && !done.has(id)) {
      done.add(id);
      path.push(id);
      id = cells.get(id)!.getAttribute("parent");
    }
    if (path.includes(id)) cells.get(path[path.length - 1])!.removeAttribute("parent");
  }
}

type Geometry = [x: number, y: number, w: number, h: number];

/** Read a number. Nothing counts as 0, and anything else that is not a number as null. */
function readLength(element: Element, name: string): number | null {
  return parseNumber(element.getAttribute(name) || "0");
}

/** Read an x or y. What is not a number counts as 0. */
export function readPosition(element: Element | null | undefined, name: string): number {
  return (element && readLength(element, name)) ?? 0;
}

/** Return x, y, width and height of a cell, or null if they are missing or invalid. */
export function parseGeometry(cell: Element): Geometry | null {
  const geometry = findFirst(cell, "mxGeometry");
  if (!geometry) return null;
  const values = ["x", "y", "width", "height"].map((name) => readLength(geometry, name));
  return values.includes(null) ? null : (values as Geometry);
}

type CellIndex = { byId: Map<string, Element>; byParent: Map<string, Element[]> };

const cellsOfPages = new WeakMap<Element, CellIndex>();

function indexCells(page: Element): CellIndex {
  const known = cellsOfPages.get(page);
  if (known) return known;
  const index: CellIndex = { byId: new Map(), byParent: new Map() };
  for (const cell of findAll(page, "mxCell")) {
    const [id, parent] = [attribute(cell, "id"), attribute(cell, "parent")];
    // The first one counts if an id is repeated
    if (!index.byId.has(id)) index.byId.set(id, cell);
    const siblings = index.byParent.get(parent);
    if (siblings) siblings.push(cell);
    else index.byParent.set(parent, [cell]);
  }
  cellsOfPages.set(page, index);
  return index;
}

export function findCell(id: string | null, page: Element): Element | null {
  return (id !== null && indexCells(page).byId.get(id)) || null;
}

/** Return the cells whose parent has an id. */
export function findCellsIn(parentId: string, page: Element): Element[] {
  return indexCells(page).byParent.get(parentId) ?? [];
}

/** Absolute position of the parent of a cell. The layers ("0" and "1") are at the origin. */
export function getParentPosition(parentId: string | null, page: Element): Point {
  if (!parentId || parentId === "0" || parentId === "1") return [0, 0];
  const parent = findCell(parentId, page);
  const geometry = parent && parseGeometry(parent);
  return geometry ? getAbsolutePosition(parent, geometry[0], geometry[1], page) : [0, 0];
}

/**
 * Absolute position of a cell from the x and y of its geometry.
 *
 * These count from the parent in px or, if the geometry is relative, as fractions of the
 * parent's size plus an offset in px. (Labels of connectors are placed along the line instead.)
 */
export function getAbsolutePosition(cell: Element, x: number, y: number, page: Element): Point {
  const parentId = cell.getAttribute("parent");
  const [parentX, parentY] = getParentPosition(parentId, page);
  const geometry = findChildren(cell, "mxGeometry")[0];
  const parent = findCell(parentId, page);
  if (geometry && attribute(geometry, "relative") === "1" && parent && attribute(parent, "edge") !== "1") {
    const [, , width, height] = parseGeometry(parent) ?? [0, 0, 0, 0];
    const offset = findChildren(geometry, "mxPoint", "offset")[0];
    x = x * width + readPosition(offset, "x");
    y = y * height + readPosition(offset, "y");
  }
  return [parentX + x, parentY + y];
}

/** Return the cells of a page and the order draw.io paints them in: a shape, then its children. */
export function getDrawOrder(page: Element): [cells: Element[], order: Map<string, number>] {
  const cells = findAll(page, "mxCell");
  const byId = new Map<string, Element>();
  const children = new Map<string, string[]>();
  for (const cell of cells) {
    const id = cell.getAttribute("id");
    if (id === null) continue;
    if (!byId.has(id)) byId.set(id, cell);
    const parent = cell.getAttribute("parent");
    if (!parent) continue;
    const siblings = children.get(parent);
    if (siblings) siblings.push(id);
    else children.set(parent, [id]);
  }
  const order = new Map<string, number>();
  const visited = new Set<string>();
  const isDrawn = (id: string) => ["vertex", "edge"].some((name) => attribute(byId.get(id)!, name) === "1");
  const visit = (parent: string): void => {
    for (const id of children.get(parent) ?? []) {
      if (visited.has(id)) continue;
      visited.add(id);
      if (isDrawn(id)) order.set(id, order.size);
      visit(id);
    }
  };
  visit(children.has("0") ? "0" : "1");
  if (!order.size) {
    for (const id of byId.keys()) if (isDrawn(id)) order.set(id, order.size);
  }
  return [cells, order];
}

/** Return the width and height of a page (px), or null if it has none. */
export function extractPageSize(page: Element): [number, number] | null {
  const [width, height] = [parseNumber(page.getAttribute("pageWidth")), parseNumber(page.getAttribute("pageHeight"))];
  if (width === null || height === null) return null;
  const scale = parseNumber(page.getAttribute("pageScale") || page.getAttribute("scale")) ?? 1;
  return scale > 0 ? [width * scale, height * scale] : [width, height];
}
