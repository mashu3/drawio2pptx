/** Writes the intermediate model to slides. */
import { DEFAULT_SLIDE_SIZE_PX, MAX_SLIDE_SIZE_PX, MIN_SLIDE_SIZE_PX, type ConversionConfig } from "../config";
import { pxToEmu } from "../geom/units";
import type { ConversionLogger } from "../logger";
import { create, Label, type ConnectorElement, type Element, type Page } from "../model/model";
import { attachConnector } from "./connector_shape";
import { addConnector } from "./connectors";
import { addTextBox, rotateWith, ShapeWriter } from "./shapes";
import { Slide, type Drawn } from "./slide";
import { addTable } from "./tables";
import { hasImages, isWebLink } from "./text";
import { descendants, el, type XmlNode } from "./xml";

/** How draw.io links to a page: this and the id of the page. */
const PAGE_LINK = "data:page/id,";

/** Slides and their size (EMU). */
export interface Presentation {
  width: number;
  height: number;
  slides: Slide[];
}

/** Create a presentation with a slide for each page. */
export async function writePages(
  pages: Page[], config: ConversionConfig, logger: ConversionLogger,
): Promise<Presentation> {
  // PowerPoint has one slide size per file, so use one that fits every page
  const sized = pages.filter((page) => page.width && page.height);
  const size = sized.length
    ? [Math.max(...sized.map((page) => page.width!)), Math.max(...sized.map((page) => page.height!))]
    : DEFAULT_SLIDE_SIZE_PX;
  if (Math.max(...size) > MAX_SLIDE_SIZE_PX) {
    logger.warn("The diagram is larger than the largest slide of PowerPoint, so part of it is cut off");
  }
  const [width, height] = size.map((length) =>
    pxToEmu(Math.min(Math.max(length, MIN_SLIDE_SIZE_PX), MAX_SLIDE_SIZE_PX)));
  const shapeWriter = new ShapeWriter(config, logger);
  const slides: Slide[] = [];
  const pageLinks: PageLink[] = [];
  const names = new Set<string>();
  for (const page of pages) {
    const slide = new Slide();
    await writeSlide(slide, page.elements, { shapeWriter, config, logger, pageLinks });
    if (page.name && !names.has(page.name)) { // The names of slides are unique
      names.add(page.name);
      slide.name = page.name;
    }
    slide.background = page.background;
    slides.push(slide);
  }

  // Links to pages, now that all slides exist
  for (const { slide, link, nodes } of pageLinks) {
    const target = pages.findLastIndex(({ id }) => id === link.slice(PAGE_LINK.length));
    if (target < 0) logger.warn(`Link '${link.slice(0, 60)}' was left out`);
    else setLink(nodes, { "r:id": slide.relate({ slide: target + 1 }), action: "ppaction://hlinksldjump" });
  }
  return { width, height, slides };
}

/** A link from what was drawn for an element to another page. */
interface PageLink {
  slide: Slide;
  link: string;
  nodes: XmlNode[];
}

interface Context {
  shapeWriter: ShapeWriter;
  config: ConversionConfig;
  logger: ConversionLogger;
  pageLinks: PageLink[];
}

async function writeSlide(slide: Slide, elements: Element[], context: Context): Promise<void> {
  const shapes = new Map<string | null, Drawn>();
  const connectors: [ends: XmlNode, element: ConnectorElement][] = [];
  await addElements(slide, elements, context, shapes, connectors);

  // Shapes can be in front of their connectors, so attach connectors when all shapes exist
  for (const [ends, element] of connectors) {
    attachConnector(ends, element.points, shapes.get(element.source_id), shapes.get(element.target_id));
  }
}

/** Add elements to a slide, and collect the shapes and connectors to attach to each other. */
async function addElements(
  slide: Slide, elements: Element[], context: Context,
  shapes: Map<string | null, Drawn>, connectors: [ends: XmlNode, element: ConnectorElement][],
): Promise<void> {
  const { shapeWriter, config } = context;
  for (const element of elements) {
    const count = slide.nodes.length;
    if (element.type === "group") {
      await addElements(slide, element.elements, context, shapes, connectors);
      addGroup(slide, "group", element.id, count);
    } else if (element.type === "shape") {
      const shape = await shapeWriter.add(slide, element);
      if (shape) shapes.set(element.id, shape);
    } else if (element.type === "table") {
      shapes.set(element.id, addTable(slide, element, config));
      const { id, link, columns, rows, cells } = element;
      for (const { label, row, column } of cells) {
        const x = columns.slice(0, column).reduce((sum, size) => sum + size, element.x);
        const y = rows.slice(0, row).reduce((sum, size) => sum + size, element.y);
        if (label) await shapeWriter.addLabelImages(slide, label, { id, link, x, y });
      }
    } else if (element.type === "connector") {
      const ends = addConnector(slide, element);
      if (ends) connectors.push([ends, element]);
      if (element.jumps && slide.nodes.length > count + 1) addGroup(slide, "connector-group", element.id, count);
    } else {
      const name = element.id ? `drawio2pptx:text:${element.id}` : null;
      const { label, rotation } = element;
      const [x, y] = rotation ? rotateWith([label.x, label.y], [label.w, label.h], [0, 0], rotation) : [label.x, label.y];
      addTextBox(slide, name, create(Label, { ...label, x, y }), element.x, element.y, config, rotation);
      await shapeWriter.addLabelImages(slide, label, element, rotation);
    }
    // Images move with their text, and the texts of a drawing with the shape
    const isText = element.type === "shape" || element.type === "text";
    const hasParts = (element.type === "shape" && element.texts.length > 0) || (isText && hasImages(element.label));
    if (hasParts && slide.nodes.length > count + 1) addGroup(slide, "label-group", element.id, count);
    const nodes = slide.nodes.slice(count);
    if (element.description && nodes.length) {
      descendants(nodes[0]).find(({ name }) => name === "p:cNvPr")!.attributes.descr = element.description;
    }
    if (element.link) addLink(slide, element, nodes, context);
  }
}

/** Put what was drawn for a group, or for an element with several parts, into a group of PowerPoint. */
function addGroup(slide: Slide, kind: string, id: string | null, start: number): void {
  if (slide.nodes.length > start) slide.groupFrom(start, id ? `drawio2pptx:${kind}:${id}` : null);
}

/** Link everything that was drawn for an element to its URL. Links to pages follow when all slides exist. */
function addLink(slide: Slide, { link }: Element, nodes: XmlNode[], { logger, pageLinks }: Context): void {
  if (link?.startsWith(PAGE_LINK)) {
    pageLinks.push({ slide, link, nodes });
    return;
  }
  if (!link || !isWebLink(link)) {
    logger.warn(`Link '${link?.slice(0, 60)}' was left out`);
    return;
  }
  setLink(nodes, { "r:id": slide.relate({ link }) });
}

function setLink(nodes: XmlNode[], attributes: XmlNode["attributes"]): void {
  for (const { name, children } of nodes.flatMap(descendants)) {
    if (name === "p:nvGrpSpPr") continue;
    for (const child of children) {
      if (typeof child !== "string" && child.name === "p:cNvPr") child.children.push(el("a:hlinkClick", attributes));
    }
  }
}
