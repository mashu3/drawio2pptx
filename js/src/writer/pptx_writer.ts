/** Writes the intermediate model to slides. */
import { DEFAULT_SLIDE_SIZE_PX, MAX_SLIDE_SIZE_PX, type ConversionConfig } from "../config";
import { pxToEmu } from "../geom/units";
import type { ConversionLogger } from "../logger";
import type { ConnectorElement, Element, Page } from "../model/model";
import { attachConnector } from "./connector_shape";
import { addConnector } from "./connectors";
import { addTextBox, ShapeWriter } from "./shapes";
import { Slide, type Drawn } from "./slide";
import { isWebLink } from "./text";
import { descendants, el, type XmlNode } from "./xml";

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
  const [width, height] = size.map((length) => pxToEmu(Math.min(length, MAX_SLIDE_SIZE_PX)));
  const shapeWriter = new ShapeWriter(config, logger);
  const slides: Slide[] = [];
  for (const page of pages) slides.push(await writeSlide(page.elements, shapeWriter, config, logger));
  return { width, height, slides };
}

async function writeSlide(
  elements: Element[], shapeWriter: ShapeWriter, config: ConversionConfig, logger: ConversionLogger,
): Promise<Slide> {
  const slide = new Slide();
  const shapes = new Map<string | null, Drawn>();
  const connectors: [ends: XmlNode, element: ConnectorElement][] = [];
  for (const element of elements) {
    const count = slide.nodes.length;
    if (element.type === "shape") {
      const shape = await shapeWriter.add(slide, element);
      if (shape) shapes.set(element.id, shape);
    } else if (element.type === "connector") {
      const ends = addConnector(slide, element);
      if (ends) connectors.push([ends, element]);
    } else {
      const name = element.id ? `drawio2pptx:text:${element.id}` : null;
      addTextBox(slide, name, element.label, element.x, element.y, config);
    }
    if (element.link) addLink(slide, element, slide.nodes.slice(count), logger);
  }

  // Shapes can be in front of their connectors, so attach connectors when all shapes exist
  for (const [ends, element] of connectors) {
    attachConnector(ends, element.points, shapes.get(element.source_id), shapes.get(element.target_id));
  }
  return slide;
}

/** Link everything that was drawn for an element to its URL. */
function addLink(slide: Slide, { link }: Element, nodes: XmlNode[], logger: ConversionLogger): void {
  if (!link || !isWebLink(link)) {
    logger.warn(`Link '${link?.slice(0, 60)}' was left out`);
    return;
  }
  const target = slide.relate({ link });
  for (const { name, children } of nodes.flatMap(descendants)) {
    if (name === "p:nvGrpSpPr") continue;
    for (const child of children) {
      if (typeof child !== "string" && child.name === "p:cNvPr") child.children.push(el("a:hlinkClick", { "r:id": target }));
    }
  }
}
