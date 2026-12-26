/**
 * Stores the intermediate model as JSON, and reads it again.
 *
 * Values that are equal to the default are left out, so that the files stay short.
 */
import {
  Arrow, ConnectorElement, Gradient, GroupElement, Header, InlineImage, Label, LineJumps, Page, Picture, Shadow,
  ShapeElement, Style, TableCell, TableElement, TextElement, TextParagraph, TextRun, Transform, VectorPart, type Element,
} from "./model";

type Data = Record<string, unknown>;
type Type = new () => object;

const ELEMENTS: Record<Element["type"], Type> = {
  shape: ShapeElement, connector: ConnectorElement, text: TextElement, group: GroupElement,
  table: TableElement,
};

/** The types of values that are not plain numbers, texts or lists of them, by their name. */
const TYPES: Record<string, Type> = {
  paragraphs: TextParagraph, runs: TextRun, parts: VectorPart, gradient: Gradient, label: Label, texts: Label,
  picture: Picture, image: InlineImage, header: Header, transform: Transform, style: Style, shadow: Shadow,
  start_arrow: Arrow, end_arrow: Arrow, jumps: LineJumps, cells: TableCell, top: Style, left: Style, bottom: Style, right: Style,
};

/** Fields without a default. They are always written. */
const REQUIRED: [Type, string][] = [[TextRun, "text"], [Arrow, "type"], [Header, "size"], [Gradient, "color"]];

function encode(value: unknown): unknown {
  if (Array.isArray(value)) return value.map(encode);
  if (value === null || typeof value !== "object") return value;
  const type = value.constructor as Type;
  const defaults = new type() as Data;
  const isNeeded = ([name, content]: [string, unknown]) =>
    JSON.stringify(content) !== JSON.stringify(defaults[name]) ||
    (name === "type" && type !== Arrow) || REQUIRED.some(([owner, field]) => owner === type && field === name);
  return Object.fromEntries(Object.entries(value).filter(isNeeded).map(([name, content]) => [name, encode(content)]));
}

function decode(type: Type, data: Data): object {
  const result = new type();
  for (const [name, value] of Object.entries(data)) {
    const inner = TYPES[name];
    let content = value;
    if (name === "elements") content = (value as (Data & Element)[]).map((item) => decode(ELEMENTS[item.type], item));
    else if (inner && Array.isArray(value)) content = value.map((item) => decode(inner, item));
    else if (inner && value !== null) content = decode(inner, value as Data);
    Object.assign(result, { [name]: content });
  }
  return result;
}

/** Return the pages as JSON text. */
export function pagesToJson(pages: Page[]): string {
  return `${JSON.stringify({ pages: encode(pages) }, null, 2)}\n`;
}

/** Read pages written by pagesToJson. */
export function pagesFromJson(text: string): Page[] {
  const { pages } = JSON.parse(text) as { pages: Data[] };
  return pages.map((data) => decode(Page, data) as Page);
}
