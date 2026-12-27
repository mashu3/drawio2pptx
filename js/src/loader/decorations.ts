/** Adds what shapes and connectors can have besides their own drawing: copies behind them, and a badge with a number. */
import { styleNumber, type StyleValues } from "../data/shapes";
import { attribute } from "../dom";
import { DEFAULT_FONT_FAMILY } from "../fonts";
import { labelPoint, type Point } from "../geom/polyline";
import {
  create, Label, ShapeElement, Style, TextElement, TextParagraph, TextRun, type Element as ModelElement,
} from "../model/model";
import { modulo } from "../numbers";
import { estimateSize } from "./labels";
import { parseStyle } from "./style";

type Item = [cell: Element, elements: ModelElement[]];

const MAX_COPIES = 10;
/** Around the text of a badge, with its border. */
const BADGE_PADDING = 3;
/** How far a badge reaches into its shape. */
const BADGE_OFFSET = 4;

/** The copies behind a shape, from back to front. They have no text. */
function makeCopies(shape: ShapeElement, style: StyleValues): ShapeElement[] {
  const { fill, stroke } = shape.style;
  if (style.multiple !== "1" || !(fill || stroke || shape.parts.length || shape.picture)) return [];
  const [dx, dy] = [styleNumber(style, "multipleDx", 8), styleNumber(style, "multipleDy", -8)];
  const count = Math.min(Math.trunc(styleNumber(style, "multipleCount", 2)), MAX_COPIES);
  const copies: ShapeElement[] = [];
  for (let index = count; index > 0; index--) {
    copies.push(create(ShapeElement, {
      ...shape, id: `${shape.id}-copy-${index}`, link: null, description: null, label: null, texts: [],
      x: shape.x + index * dx, y: shape.y + index * dy, style: create(Style, { ...shape.style, shadow: null }),
    }));
  }
  if (copies.length) [copies[0].style, shape.style] = [shape.style, copies[0].style]; // One shadow behind all of them
  return copies;
}

/** A text in a yellow box whose lower left corner is at this point. It turns around this corner. */
function makeBadge(text: string, x: number, y: number, rotation: number): TextElement {
  const run = create(TextRun, { text, font_family: DEFAULT_FONT_FAMILY, font_size: 12 });
  const paragraphs = [create(TextParagraph, { runs: [run] })];
  const [w, h] = estimateSize(paragraphs).map((size) => size + 2 * BADGE_PADDING);
  const label = create(Label, {
    paragraphs, y: -h, w, h, inside: false, insets: [BADGE_PADDING, BADGE_PADDING, BADGE_PADDING, BADGE_PADDING],
    word_wrap: false, fill: "FFFF00", border: "808080",
  });
  return create(TextElement, { x, y, label, rotation });
}

function decode(text: string): string {
  try {
    return decodeURIComponent(text);
  } catch {
    return text;
  }
}

/** Return the cells of a page together with their copies and badges. The lines are the paths of the connectors. */
export function decorate(items: Item[], lines: Map<Element, [values: StyleValues, path: Point[]]>): Item[] {
  let number = 0;
  return items.map(([cell, elements]): Item => {
    const style = parseStyle(attribute(cell, "style"));
    const [first] = elements;
    const line = lines.get(cell);
    const result = first.type === "shape" && !line ? [...makeCopies(first, style), ...elements] : [...elements];
    if (style.enumerate === "1") {
      const text = decode(style.enumerateValue ?? "") || String(++number);
      let [x, y] = line ? labelPoint(line[1], 0, 0) : [0, 0];
      if (!line && (first.type === "shape" || first.type === "table")) {
        const width = first.type === "table" ? first.columns.reduce((sum, column) => sum + column, 0) : first.w;
        [x, y] = [first.x + width - BADGE_OFFSET, first.y + BADGE_OFFSET];
      }
      // Like the text of the shape
      const rotation = styleNumber(style, "rotation", 0) - ((style.horizontal ?? "1") === "0" ? 90 : 0);
      result.push(makeBadge(text, x, y, modulo(rotation, 360)));
    }
    return [cell, result];
  });
}
