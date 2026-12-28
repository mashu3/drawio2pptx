/** Fits the elements of a page on its slide. */
import { DEFAULT_SLIDE_SIZE_PX, SLIDE_MARGIN_PX } from "../config";
import { rotate } from "../geom/perimeter";
import type { Point } from "../geom/polyline";
import type { Element, Page, ShapeElement, TextElement } from "../model/model";
import { findText } from "./labels";

type Bounds = [left: number, top: number, right: number, bottom: number];

function join(boxes: Bounds[]): Bounds {
  return boxes.reduce((a, b) => [
    Math.min(a[0], b[0]), Math.min(a[1], b[1]), Math.max(a[2], b[2]), Math.max(a[3], b[3]),
  ]);
}

/** The area of a shape with its texts and their images, which can be larger than the shape. */
function getShapeBounds(shape: ShapeElement): Bounds {
  const boxes = [[0, 0, shape.w, shape.h]];
  for (const label of [shape.label, ...shape.texts]) {
    if (!label || (label.inside && label.shrink)) continue;
    boxes.push(label.paragraphs.length ? findText(label) : [label.x, label.y, label.w, label.h]);
    for (const { image } of label.paragraphs.flatMap((paragraph) => paragraph.runs)) {
      if (!image) continue;
      const [w, h] = label.vertical ? [image.h, image.w] : [image.w, image.h];
      boxes.push([label.x + image.x + (image.w - w) / 2, label.y + image.y + (image.h - h) / 2, w, h]);
    }
  }
  const center: Point = [shape.x + shape.w / 2, shape.y + shape.h / 2];
  return join(boxes.flatMap(([x, y, w, h]) => [x, x + w].flatMap((cornerX) => [y, y + h].map((cornerY): Bounds => {
    const [turnedX, turnedY] = rotate([shape.x + cornerX, shape.y + cornerY], shape.transform.rotation, center);
    return [turnedX, turnedY, turnedX, turnedY];
  }))));
}

function getTextBounds({ x, y, label, rotation }: TextElement): Bounds {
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
