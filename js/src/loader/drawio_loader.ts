/** Reads draw.io files into the intermediate model. */
import type { ConversionConfig } from "../config";
import { attribute } from "../dom";
import { outlineOfLine, type Outline } from "../geom/perimeter";
import type { ConversionLogger } from "../logger";
import { create, Page, type Element as ModelElement } from "../model/model";
import { StencilLibrary } from "../stencil/library";
import { fitPage } from "./bounds";
import { readConnector, sortConnectors } from "./connectors";
import { extractPageSize, getDrawOrder } from "./geometry";
import { readPages } from "./pages";
import { ShapeResolver } from "./resolver";
import { ShapeReader } from "./shapes";
import { expandNamedStyle } from "./style";

/** Return the pages of a draw.io file. The list is empty if the file has no diagram. */
export async function loadPages(content: string, config: ConversionConfig, logger: ConversionLogger): Promise<Page[]> {
  const reader = new ShapeReader(new ShapeResolver(new StencilLibrary(config, logger), logger));
  const pages: Page[] = [];
  for (const page of await readPages(content, logger)) pages.push(await extractPage(page, reader));
  return pages;
}

/** Convert the <mxGraphModel> element of a page. */
async function extractPage(xml: Element, reader: ShapeReader): Promise<Page> {
  const [cells, drawOrder] = getDrawOrder(xml);
  for (const cell of cells) {
    if (attribute(cell, "style")) cell.setAttribute("style", expandNamedStyle(attribute(cell, "style")));
  }

  const elements: [order: number, element: ModelElement][] = [];
  const add = (cell: Element, added: ModelElement[]) => {
    // Captions and labels are in front of the shape or line they belong to
    const order = drawOrder.get(cell.getAttribute("id") ?? "") ?? 0;
    elements.push(...added.map((element): [number, ModelElement] => [order, element]));
  };

  // Shapes come first, because connectors depend on them
  const outlines = new Map<string | null, Outline>();
  for (const cell of cells) {
    const id = cell.getAttribute("id");
    const result = attribute(cell, "vertex") === "1" ? await reader.read(cell, xml) : null;
    if (!result) continue;
    add(cell, result.elements);
    if (id) outlines.set(id, result.outline);
  }
  for (const cell of sortConnectors(cells.filter((item) => attribute(item, "edge") === "1"))) {
    const id = cell.getAttribute("id");
    const [connector, ...labels] = readConnector(cell, xml, outlines);
    if (!connector) continue;
    add(cell, [connector, ...labels]);
    if (id) outlines.set(id, outlineOfLine(connector.points));
  }

  elements.sort((a, b) => a[0] - b[0]);
  const size = extractPageSize(xml);
  const page = create(Page, {
    width: size?.[0] ?? null, height: size?.[1] ?? null, elements: elements.map(([, element]) => element),
  });
  fitPage(page);
  return page;
}
