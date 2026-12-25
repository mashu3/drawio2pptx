/** Turns the vertices of draw.io into shapes of the intermediate model. */
import { lookup } from "../data/lookup";
import { shapeSize, styleNumber, type StyleValues } from "../data/shapes";
import { attribute } from "../dom";
import { DEFAULT_FONT_FAMILY } from "../fonts";
import type { Outline } from "../geom/perimeter";
import { Rect } from "../geom/rect";
import {
  create, Header, Label, Picture, ShapeElement, Style, TextElement, TextParagraph, TextRun, Transform,
} from "../model/model";
import { modulo } from "../numbers";
import { getAbsolutePosition, parseGeometry } from "./geometry";
import { buildLabel } from "./labels";
import type { ShapeResolver } from "./resolver";
import { CellStyle } from "./style";
import { estimateTextSize, readText } from "./text";

/** Where a line may break: at white space, and next to any Chinese, Japanese or Korean character. */
const LINE_BREAK = /[\s\u3000-\u30ff\u3400-\u9fff\uac00-\ud7af\uf900-\ufaff\uff00-\uffef\u{20000}-\u{3ffff}]/u;

/** Shapes that turn as a whole with "direction". */
const ARROWS = ["right_arrow", "notched_right_arrow"];

/**
 * Return the URL of an image that belongs to draw.io (img/...), and any other path unchanged.
 *
 * Other paths can be local files. They must never be sent to a server, because they can
 * contain names of users and folders.
 */
function normalizeImagePath(path: string): string {
  const relative = path.replace(/^\/+/, "");
  return relative.startsWith("img/") && !path.startsWith("//") ? `https://app.diagrams.net/${relative}` : path;
}

/** Rotation and mirroring of a shape. The direction of an arrow is part of its rotation. */
function buildTransform(style: StyleValues, shapeType: string): Transform {
  const [flipH, flipV] = [style.flipH === "1", style.flipV === "1"];
  const turn = lookup({ north: 270, south: 90, east: 0, west: 180 }, (style.direction ?? "").toLowerCase());
  if (ARROWS.includes(shapeType) && turn !== undefined) {
    // A mirrored arrow points the other way
    return create(Transform, { rotation: modulo(turn + 180 * (Number(flipH) + Number(flipV)), 360) });
  }
  return create(Transform, { rotation: styleNumber(style, "rotation", 0), flip_h: flipH, flip_v: flipV });
}

/** Position and size of the image inside a box. */
function placeIcon(style: StyleValues, boxW: number, boxH: number): Partial<Picture> {
  const [w, h] = [styleNumber(style, "imageWidth", 24), styleNumber(style, "imageHeight", 24)];
  const gap = styleNumber(style, "spacing", 2) + 5;
  const x = style.imageAlign === "center" ? (boxW - w) / 2 : style.imageAlign === "right" ? boxW - w - gap : gap;
  const align = style.imageVerticalAlign;
  const y = align === "top" ? gap : align === "bottom" ? boxH - h - gap : (boxH - h) / 2;
  return { x, y, w, h };
}

/** What shapes and connectors have in common. */
export function buildStyle(cell: CellStyle, page: Element): Partial<Style> {
  const opacity = cell.opacity;
  return {
    stroke_width: cell.number("strokeWidth", 1), dash: cell.dash, fill_opacity: opacity.fill,
    stroke_opacity: opacity.stroke, has_shadow: cell.hasShadow(page),
  };
}

/** Reads vertices. */
export class ShapeReader {
  constructor(private readonly resolver: ShapeResolver) {}

  /**
   * Return the shape of a cell, its caption, and its outline for the connectors.
   *
   * There is no shape if it has no size, and the result is null if the cell has no geometry.
   */
  async read(
    cell: Element, page: Element,
  ): Promise<{ outline: Outline; elements: (ShapeElement | TextElement)[] } | null> {
    const geometry = parseGeometry(cell);
    if (!geometry) return null;
    const [, , w, h] = geometry;
    const [x, y] = getAbsolutePosition(cell, geometry[0], geometry[1], page);
    const style = new CellStyle(cell);
    const outline: Outline = { area: new Rect(x, y, w, h), shapeType: style.shapeType, style: style.values, line: [] };
    if (w <= 0 || h <= 0) return { outline, elements: [] };
    const shape = await this.buildShape(cell, page, style, outline);
    const caption = readCaption(shape, outline);
    return { outline, elements: caption ? [shape, caption] : [shape] };
  }

  private async buildShape(cell: Element, page: Element, style: CellStyle, outline: Outline): Promise<ShapeElement> {
    const { area: { x, y, w, h }, shapeType } = outline;
    const { values } = style;
    const shape = create(ShapeElement, {
      id: cell.getAttribute("id"), link: cell.getAttribute("link"), x, y, w, h,
      transform: buildTransform(values, shapeType),
      style: create(Style, {
        ...buildStyle(style, page), fill: style.fill, stroke: style.stroke, gradient_color: style.gradientColor,
        gradient_direction: values.gradientDirection || null,
      }),
    });
    const { image } = values;
    // Only shape=image is an image. Any other box keeps its look and shows a small icon
    const isImage = Boolean(image) && shapeType !== "rectangle" && shapeType !== "label";
    if (image) {
      shape.picture = create(Picture, {
        source: normalizeImagePath(image), ...(isImage ? { w, h } : placeIcon(values, w, h)),
        stretch: !isImage || values.imageAspect === "0", opacity: style.opacity.all,
      });
    }
    if (isImage) shape.style.fill = shape.style.stroke = null;
    else Object.assign(shape, await this.resolver.resolve(shapeType, values, w, h));
    if (shape.preset === "rect" && !shape.parts.length && values.rounded === "1") shape.preset = "roundRect";

    shape.label = readLabel(cell, style, shape, shapeType, isImage);
    if (shapeType === "swimlane" && shapeSize(shapeType, values, "startSize") > 0) {
      shape.header = create(Header, {
        size: shapeSize(shapeType, values, "startSize"), horizontal: (values.horizontal ?? "1") === "1",
        line: values.swimlaneLine !== "0", body_fill: style.swimlaneFill,
      });
    }
    fitFrame(shape, shapeType, values);
    return shape;
  }
}

function readLabel(
  cell: Element, style: CellStyle, shape: ShapeElement, shapeType: string, isImage: boolean,
): Label | null {
  const paragraphs = readText(attribute(cell, "value"), style.fontColor, style.text);
  if (!paragraphs.length) return null;
  // A label of single words stays on one line, because PowerPoint would break within a long word
  const wordWrap = style.wordWrap && paragraphs.some(({ runs }) => LINE_BREAK.test(runs.map((run) => run.text).join("")));
  return buildLabel(
    paragraphs, shapeType, style.values, shape.w, shape.h, isImage, wordWrap, style.labelBackground,
  );
}

/** The name that is part of a Kubernetes icon. */
function readCaption(shape: ShapeElement, { shapeType, style }: Outline): TextElement | null {
  if (shapeType !== "mxgraph.kubernetes.icon2" || style.kubernetesLabel !== "1" || !shape.parts.length) return null;
  const name = style.prIcon ?? "";
  const isTall = name === "control_plane";
  const lines = isTall ? name.split("_") : [name.replaceAll("_", "-")];
  const size = (isTall ? 0.12 : 0.2) * Math.min(shape.w, shape.h);
  const paragraphs = lines.map((text) => create(TextParagraph, {
    runs: [create(TextRun, {
      text, font_family: DEFAULT_FONT_FAMILY, font_size: size, font_color: shape.style.stroke,
    })],
  }));
  const [w, h] = estimateTextSize(paragraphs);
  return create(TextElement, {
    x: shape.x + (shape.w - w) / 2, y: shape.y + shape.h * (isTall ? 0.78 : 0.75) - h / 2,
    label: create(Label, { paragraphs, w, h, inside: false, word_wrap: false }),
  });
}

/** Adapt the frame of shapes for which PowerPoint uses it in another way than draw.io. */
function fitFrame(shape: ShapeElement, shapeType: string, style: StyleValues): void {
  const { x, y, w, h, label } = shape;
  if (shapeType === "step" && "size" in style) {
    // Leave a gap to the next step
    shape.w = Math.max(w - Math.max(0, Math.min(styleNumber(style, "size", 0) * 0.1, w * 0.3)), 1);
  } else if (ARROWS.includes(shapeType) && ["north", "south"].includes((style.direction ?? "").toLowerCase())) {
    // draw.io gives the frame of the turned arrow, and PowerPoint needs the one before turning it
    [shape.x, shape.y, shape.w, shape.h] = [x + (w - h) / 2, y + (h - w) / 2, h, w];
  } else {
    return;
  }
  if (label?.inside) {
    [label.w, label.h] = [shape.w, shape.h];
  } else if (label) {
    label.x += x - shape.x;
    label.y += y - shape.y;
  }
}
