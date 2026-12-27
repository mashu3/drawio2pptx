/** Reads draw.io files into the intermediate model. */
import type { ConversionConfig } from "../config";
import type { StyleValues } from "../data/shapes";
import { attribute } from "../dom";
import { outlineOfLine, type Outline } from "../geom/perimeter";
import type { Point } from "../geom/polyline";
import type { ConversionLogger } from "../logger";
import { normalizeImagePath } from "../media/image_utils";
import { create, GroupElement, Page, Picture, ShapeElement, type Element as ModelElement } from "../model/model";
import { StencilLibrary } from "../stencil/library";
import { fitPage } from "./bounds";
import { parseColor } from "./color";
import { isLabel, readConnector, sortConnectors } from "./connectors";
import { decorate } from "./decorations";
import { markFormulas } from "./formulas";
import { extractPageSize, getDrawOrder, repairGeometry } from "./geometry";
import { groupElements } from "./groups";
import { setLanguages } from "./languages";
import { addLineJumps } from "./line_jumps";
import { readPages, type PageXml } from "./pages";
import { ShapeResolver } from "./resolver";
import { ShapeReader } from "./shapes";
import { expandNamedStyle, resolveColorReferences, parseStyle } from "./style";
import { convertTables } from "./tables";

/** Id of the image or page behind a diagram. */
const BACKGROUND = "background";

/** Return the pages of a draw.io file. The list is empty if the file has no diagram. */
export async function loadPages(content: string, config: ConversionConfig, logger: ConversionLogger): Promise<Page[]> {
  const reader = new ShapeReader(new ShapeResolver(new StencilLibrary(config, logger), logger));
  const pages: Page[] = [];
  for (const page of await readPages(content, logger)) pages.push(await extractPage(page, reader, logger));
  setLanguages(pages);
  return pages;
}

/** Warn about images that cannot be placed, and find the formulas. */
function prepareLabels(xml: Element, cells: Element[], logger: ConversionLogger): void {
  const hasVerticalImage = cells.some((cell) => {
    const { html, textDirection } = parseStyle(attribute(cell, "style"));
    return html === "1" && textDirection?.startsWith("vertical") && /<img\b/i.test(attribute(cell, "value"));
  });
  if (hasVerticalImage) logger.warn("Images in vertical text were left out");
  if (attribute(xml, "math") !== "1") return;
  for (const cell of cells) {
    const label = attribute(cell, "value");
    const isHtml = parseStyle(attribute(cell, "style")).html === "1";
    if (label) cell.setAttribute("value", markFormulas(label, isHtml, logger));
  }
}

/** Return what is drawn for the cells of a page, from back to front. */
async function readElements(xml: Element, reader: ShapeReader, logger: ConversionLogger): Promise<ModelElement[]> {
  repairGeometry(xml);
  const [cells, drawOrder] = getDrawOrder(xml);
  prepareLabels(xml, cells, logger);
  for (const cell of cells) {
    const isEdge = attribute(cell, "edge") === "1";
    if (isEdge || attribute(cell, "style")) {
      cell.setAttribute("style", expandNamedStyle(attribute(cell, "style"), isEdge));
    }
  }

  resolveColorReferences(cells);

  let items: [cell: Element, elements: ModelElement[]][] = [];
  const add = (cell: Element, elements: ModelElement[]) => {
    if (elements.length) items.push([cell, elements]);
  };

  // Shapes come first, because connectors depend on them
  const outlines = new Map<string | null, Outline>();
  const edges = new Set(cells.filter((item) => attribute(item, "edge") === "1").map((item) => item.getAttribute("id")));
  for (const cell of cells) {
    const id = cell.getAttribute("id");
    const result = attribute(cell, "vertex") === "1" ? await reader.read(cell, xml) : null;
    if (!result) continue;
    if (!edges.has(cell.getAttribute("parent")) || !isLabel(cell)) add(cell, result.elements);
    if (id) outlines.set(id, result.outline);
  }
  const lines = new Map<Element, [values: StyleValues, path: Point[]]>();
  for (const cell of sortConnectors(cells.filter((item) => attribute(item, "edge") === "1"))) {
    const id = cell.getAttribute("id");
    const connector = readConnector(cell, xml, outlines);
    if (!connector) continue;
    lines.set(cell, [parseStyle(attribute(cell, "style")), connector.points]);
    add(cell, connector.elements);
    if (id) outlines.set(id, outlineOfLine(connector.points));
  }

  const orderOf = ([cell]: [Element, unknown]) => drawOrder.get(cell.getAttribute("id") ?? "") ?? 0;
  items.sort((a, b) => orderOf(a) - orderOf(b));
  items = convertTables(items, cells, outlines);
  for (const [cell, elements] of items) elements[0].description = attribute(cell, "tooltip") || null;
  addLineJumps(items, lines, cells);
  return groupElements(decorate(items, lines), cells);
}

/** Make the ids of a page in the background different from those of the page in front of it. */
function prefixIds(elements: ModelElement[]): void {
  const prefix = (id: string | null) => (id ? `${BACKGROUND}:${id}` : id);
  for (const element of elements) {
    element.id = prefix(element.id);
    if (element.type === "group") prefixIds(element.elements);
    if (element.type !== "connector") continue;
    element.source_id = prefix(element.source_id);
    element.target_id = prefix(element.target_id);
  }
}

/** Convert a page, together with the one that is drawn behind it. */
async function extractPage(page: PageXml, reader: ShapeReader, logger: ConversionLogger): Promise<Page> {
  const xml = page.model;
  const elements = await readElements(xml, reader, logger);
  let behind: ModelElement[];
  if (page.background) {
    behind = await readElements(page.background, reader, logger);
    prefixIds(behind);
    if (behind.length) behind = [create(GroupElement, { id: BACKGROUND, elements: behind })];
  } else {
    behind = readBackgroundImage(xml, logger);
  }
  const size = extractPageSize(xml);
  const background = parseColor(attribute(xml, "background"));
  const result = create(Page, {
    id: attribute(xml, "diagramId") || null, name: attribute(xml, "diagramName") || null,
    width: size?.[0] ?? null, height: size?.[1] ?? null, background: background === "FFFFFF" ? null : background,
    elements: [...behind, ...elements],
  });
  fitPage(result);
  return result;
}

/** Return a list with the image behind the diagram, or an empty one. */
function readBackgroundImage(xml: Element, logger: ConversionLogger): ModelElement[] {
  let image: { src?: string; width?: number; height?: number } | null;
  try {
    image = JSON.parse(attribute(xml, "backgroundImage") || "null") as typeof image;
  } catch {
    return [];
  }
  const [source, w, h] = [image?.src, Number(image?.width), Number(image?.height)];
  if (source?.startsWith("data:page/")) {
    logger.warn("The page in the background was left out");
    return [];
  }
  if (!source || Number.isNaN(w) || Number.isNaN(h)) return [];
  const picture = create(Picture, { source: normalizeImagePath(source), w, h });
  return [create(ShapeElement, { id: BACKGROUND, w, h, picture })];
}
