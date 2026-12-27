/** Fits the elements of a page on its slide. */
import { DEFAULT_SLIDE_SIZE_PX, SLIDE_MARGIN_PX } from "../config";
import { rotate } from "../geom/perimeter";
import type { Point } from "../geom/polyline";
import type { Element, Page, ShapeElement, TextElement } from "../model/model";
import { modulo } from "../numbers";
import { findText } from "./labels";
import { estimateTextSize } from "./text";

type Bounds = [left: number, top: number, right: number, bottom: number];

function join(boxes: Bounds[]): Bounds {
  return boxes.reduce((a, b) => [
    Math.min(a[0], b[0]), Math.min(a[1], b[1]), Math.max(a[2], b[2]), Math.max(a[3], b[3]),
  ]);
}

function around(x: number, y: number, w: number, h: number): Bounds {
  return [x - w / 2, y - h / 2, x + w / 2, y + h / 2];
}

function getShapeBounds(shape: ShapeElement): Bounds {
  const { x, y, w, h, label } = shape;
  const [centerX, centerY] = [x + w / 2, y + h / 2];
  const isTurned = modulo(shape.transform.rotation, 180) === 90;
  const box = around(centerX, centerY, isTurned ? h : w, isTurned ? w : h);
  /** The bounds with a text of this size around a point. It turns with the shape. */
  const include = (textX: number, textY: number, width: number, height: number) => {
    const [left, top, right, bottom] = around(textX, textY, width, height);
    const corners = [left, right].flatMap((cornerX) => [top, bottom].map((cornerY): Bounds => {
      const [turnedX, turnedY] = rotate([cornerX, cornerY], shape.transform.rotation, [centerX, centerY]);
      return [turnedX, turnedY, turnedX, turnedY];
    }));
    return join([box, ...corners]);
  };
  if (!label) return box;
  if (label.inside) {
    if (label.word_wrap || label.shrink) return box;
    // It can be longer than the shape
    const [textX, textY, textW, textH] = findText(label);
    return include(x + textX + textW / 2, y + textY + textH / 2, textW, textH);
  }
  // Include the label. It is next to the shape and can be larger than it.
  let [width, height] = estimateTextSize(label.paragraphs);
  if (label.word_wrap) width = label.vertical ? label.h : label.w;
  if (label.vertical) [width, height] = [height, width];
  /** How far the center of the text is from the center of the shape. */
  const place = (away: number, size: number, text: number) =>
    Math.abs(away) < 1e-6 ? 0 : ((size + text) / 2) * Math.sign(away);
  const labelX = centerX + place(x + label.x + label.w / 2 - centerX, label.w, width);
  const labelY = centerY + place(y + label.y + label.h / 2 - centerY, label.h, height);
  return include(labelX, labelY, width, height);
}

function getTextBounds({ x, y, label, rotation }: TextElement): Bounds {
  if (!rotation) return [x, y, x + label.w, y + label.h];
  const turn = (rotation * Math.PI) / 180;
  const [cos, sin] = [Math.cos(turn), Math.sin(turn)];
  const corners = [label.x, label.x + label.w].flatMap((dx) => [label.y, label.y + label.h].map((dy) => [dx, dy]));
  return join(corners.map(([dx, dy]) => {
    const [left, top] = [x + dx * cos - dy * sin, y + dx * sin + dy * cos];
    return [left, top, left, top];
  }));
}

function getBounds(element: Element): Bounds {
  if (element.type === "shape") return getShapeBounds(element);
  if (element.type === "connector") return join(element.points.map(([x, y]) => [x, y, x, y]));
  if (element.type === "group") return join(element.elements.map(getBounds));
  if (element.type === "table") {
    const total = (sizes: number[]) => sizes.reduce((sum, size) => sum + size, 0);
    return [element.x, element.y, element.x + total(element.columns), element.y + total(element.rows)];
  }
  return getTextBounds(element);
}

function getOffset(low: number, high: number, page: number, isOffPage: boolean): number {
  if (!isOffPage && low >= -1) return 0;
  if (high - low > page) return SLIDE_MARGIN_PX - low; // the slide grows
  return isOffPage ? (page - (high - low)) / 2 - low : -low;
}

function move(elements: Element[], dx: number, dy: number): void {
  for (const element of elements) {
    if (element.type === "connector") {
      for (const path of [element, element.jumps]) {
        if (path) path.points = path.points.map(([x, y]): Point => [x + dx, y + dy]);
      }
    } else if (element.type === "group") move(element.elements, dx, dy);
    else {
      element.x += dx;
      element.y += dy;
    }
  }
}

/**
 * Move a diagram that is off its page, or continues past the left or top edge, and enlarge the
 * page if the diagram is larger.
 */
export function fitPage(page: Page): void {
  if (!page.elements.length) return;
  const [width, height] = page.width && page.height ? [page.width, page.height] : DEFAULT_SLIDE_SIZE_PX;
  const [left, top, right, bottom] = join(page.elements.map(getBounds));
  const isOffPage = right < 0 || bottom < 0 || left > width || top > height;
  const dx = getOffset(left, right, width, isOffPage);
  const dy = getOffset(top, bottom, height, isOffPage);
  if (dx || dy) move(page.elements, dx, dy);

  // Lines and rounding may touch the edge
  const [fitsX, fitsY] = [right + dx <= width + 1, bottom + dy <= height + 1];
  if (!fitsX || !fitsY) {
    page.width = fitsX ? width : right + dx + SLIDE_MARGIN_PX;
    page.height = fitsY ? height : bottom + dy + SLIDE_MARGIN_PX;
  }
}
