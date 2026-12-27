/** Turns the vertices of draw.io into shapes of the intermediate model. */
import { cornerRadius, shapeSize, styleNumber, swimlaneRadius, type StyleValues } from "../data/shapes";
import { attribute } from "../dom";
import { DEFAULT_FONT_FAMILY } from "../fonts";
import type { Outline } from "../geom/perimeter";
import { Rect } from "../geom/rect";
import { normalizeImagePath } from "../media/image_utils";
import {
  create, GLASS_FILL, Header, Label, Picture, SHAPE_FILL, SHAPE_STROKE, ShapeElement, TextElement, TextParagraph,
  TextRun, Transform, type Insets,
} from "../model/model";
import { clipPicture } from "./clipping";
import { findCell, getAbsolutePosition, parseGeometry } from "./geometry";
import { parseColor } from "./color";
import {
  boxParts, directionAngle, headlessParts, needsParts, swimlaneParts, turnBox, turnedSize, turnParts,
} from "./frames";
import { placeImages } from "./label_images";
import { buildLabel, fitLabel, isTextWithin } from "./labels";
import type { ShapeResolver } from "./resolver";
import { CellStyle, parseStyle } from "./style";
import { estimateTextSize, formatLabel, placeHtml, readText } from "./text";

/** Where a line may break: at white space, and next to any Chinese, Japanese or Korean character. */
const LINE_BREAK = /[\s\u3000-\u30ff\u3400-\u9fff\uac00-\ud7af\uf900-\ufaff\uff00-\uffef\u{20000}-\u{3ffff}]/u;

/** Rotation and mirroring of a shape. Its direction is part of its drawing. */
function buildTransform(style: StyleValues): Transform {
  return create(Transform, {
    rotation: styleNumber(style, "rotation", 0), flip_h: style.flipH === "1", flip_v: style.flipV === "1",
  });
}

type Area = [x: number, y: number, w: number, h: number];

/** Position and size of the image inside a box. */
function placeIcon(style: StyleValues, boxW: number, boxH: number): Area {
  const [w, h] = [styleNumber(style, "imageWidth", 24), styleNumber(style, "imageHeight", 24)];
  const gap = styleNumber(style, "spacing", 2) + 5;
  const x = style.imageAlign === "center" ? (boxW - w) / 2 : style.imageAlign === "right" ? boxW - w - gap : gap;
  const align = style.imageVerticalAlign;
  const y = align === "top" ? gap : align === "bottom" ? boxH - h - gap : (boxH - h) / 2;
  return [x, y, w, h];
}

/** Size of the image in the title of a swimlane. */
const TITLE_ICON = 16;
/** Smaller images (px) are left out. */
const SMALLEST_ICON = 0.01;

/** Where a shape shows its image, before it is turned by its direction. Null if it shows none, like most shapes. */
function getIconArea(shapeType: string, style: StyleValues, w: number, h: number): Area | null {
  if (shapeType === "image") return [0, 0, w, h];
  if (shapeType === "swimlane" || (shapeType === "table" && shapeSize(shapeType, style, "startSize") > 0)) {
    return [style.horizontal === "0" ? 0 : w - TITLE_ICON, 0, TITLE_ICON, TITLE_ICON];
  }
  if (shapeType === "label" || (shapeType === "rectangle" && (style.shape ?? "label") === "label")) {
    return placeIcon(style, w, h);
  }
  return null;
}

/** Give the parts of a shape its dashes and its hatching. */
function finishParts(shape: ShapeElement, style: CellStyle): void {
  for (const part of shape.parts) {
    part.dashed ||= Boolean(shape.style.dash && part.stroke);
    const color = part.fill === SHAPE_STROKE ? shape.style.stroke : part.fill;
    if (color && part.fill !== SHAPE_FILL && part.fill !== GLASS_FILL && !part.gradient) {
      part.pattern = style.getFillPattern(color);
    }
  }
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
      transform: buildTransform(values),
      style: style.build(page),
    });
    const { image } = values;
    // Only shape=image is an image. Boxes and swimlanes keep their look and show a small icon
    const isImage = Boolean(image) && shapeType === "image";
    const size = turnedSize(values, w, h);
    const area = image ? getIconArea(shapeType, values, ...size) : null;
    if (area && Math.min(area[2], area[3]) >= SMALLEST_ICON) {
      const picture = create(Picture, {
        source: normalizeImagePath(image!), x: area[0], y: area[1], w: area[2], h: area[3],
        stretch: !isImage || values.imageAspect === "0", opacity: style.opacity.fill, rotation: directionAngle(values),
      });
      clipPicture(picture, values, isImage);
      [picture.x, picture.y, picture.w, picture.h] = turnBox(values, area, w, h);
      shape.picture = picture;
    }
    if (shapeType === "mxgraph.sap.icon" && values.SAPIcon) {
      shape.picture = create(Picture, {
        source: normalizeImagePath(`img/lib/sap/${values.SAPIcon}.svg`), x: 0.2 * w, y: 0.2 * h, w: 0.6 * w, h: 0.6 * h,
      });
    }
    if (isImage) {
      shape.transform.flip_h ||= values.imageFlipH === "1";
      shape.transform.flip_v ||= values.imageFlipV === "1";
    }
    let isEmpty = isImage;
    if (!isImage) {
      const parent = findCell(cell.getAttribute("parent"), page);
      const { empty, ...look } = await this.resolver.resolve(
        shapeType, values, w, h, attribute(cell, "value"), parent && parseStyle(attribute(parent, "style")),
      );
      Object.assign(shape, look);
      isEmpty = empty;
    }
    if (isEmpty) shape.style.fill = shape.style.stroke = null;
    if (shape.preset === "line" && (values.direction === "north" || values.direction === "south")) {
      shape.preset = "upright-line";
    }
    const hasTitle = shapeType === "swimlane" || shapeType === "table";
    const title = hasTitle
      ? Math.min(shapeSize(shapeType, values, "startSize"), size[values.horizontal === "0" ? 0 : 1]) : 0;
    let radius = 0;
    if (shape.preset === "rect" && !shape.parts.length && values.rounded === "1") {
      radius = title > 0 ? swimlaneRadius(values, ...size, title) : cornerRadius(values, w, h);
      if (radius > 0 || !hasTitle) {
        shape.preset = "roundRect";
        shape.adjustments = [Math.min(radius / Math.min(w, h), 0.5)];
      }
    }
    const { style: { fill, stroke_width: strokeWidth } } = shape;
    if (["rect", "roundRect", "ellipse"].includes(shape.preset ?? "") && !shape.parts.length) {
      shape.style.line_cap = shape.style.line_join = null; // draw.io only uses them for other shapes
      if (!hasTitle) {
        const isBox = shapeType === "rectangle" || shapeType === "label";
        shape.parts = turnParts(
          boxParts(shape.preset, values, ...size, strokeWidth, Boolean(fill), isBox), values, w, h,
        );
        finishParts(shape, style);
        // Its footer and glass
        if (shape.parts.length && shape.picture) shape.picture.covered_by = shape.parts.length - 1;
      }
    }
    addLabel(cell, style, shape, shapeType, isImage);
    const { label, picture } = shape;
    if (picture && label && isTextWithin(label, picture.x, picture.y, picture.w, picture.h)) {
      label.inside = false; // Its own box is in front of the image
    }
    if (isImage) {
      // Behind the image
      shape.style.fill = parseColor(values.imageBackground);
      shape.style.stroke = parseColor(values.imageBorder);
      if (picture) picture.framed = shape.style.stroke !== null;
    }
    const bodyFill = style.swimlaneFill;
    if (title > 0 && needsParts(values, fill !== null, title, radius)) {
      const separator = parseColor(values.separatorColor);
      shape.parts = turnParts(
        swimlaneParts(values, ...size, title, bodyFill, separator, strokeWidth, fill !== null, radius), values, w, h,
      );
      finishParts(shape, style);
      if (picture && fill !== null && values.glass === "1") picture.covered_by = 1;
    } else if (title > 0) {
      shape.header = create(Header, {
        size: title, horizontal: (values.horizontal ?? "1") === "1",
        line: values.swimlaneLine !== "0", body_fill: bodyFill, body_pattern: style.getFillPattern(bodyFill),
      });
    } else if (shapeType === "swimlane" && values.fixedHeader === "0") {
      shape.style.fill = shape.style.stroke = shape.picture = null; // draw.io only shows its text
    } else if (shapeType === "swimlane") {
      Object.assign(shape.style, {
        fill: bodyFill, fill_pattern: style.getFillPattern(bodyFill), gradient_color: null,
      });
      Object.assign(shape, { preset: "rect", adjustments: [] });
      if (values.swimlaneHead === "0" || values.swimlaneBody === "0") {
        shape.parts = turnParts(headlessParts(values, ...size, strokeWidth), values, w, h);
        finishParts(shape, style);
      }
    }
    return shape;
  }
}

function addLabel(
  cell: Element, style: CellStyle, shape: ShapeElement, shapeType: string, isImage: boolean,
): void {
  const source = attribute(cell, "value");
  const paragraphs = readText(source, style.fontColor, style.text);
  if (!paragraphs.length) return;
  // A label of single words stays on one line, because PowerPoint would break within a long word
  const wordWrap = style.wordWrap && paragraphs.some(({ runs }) => LINE_BREAK.test(runs.map((run) => run.text).join("")));
  const { w, h } = shape;
  shape.label = formatLabel(
    buildLabel(paragraphs, shapeType, style.values, w, h, isImage, wordWrap, style.labelBackground), source,
    style,
  );
  const texts = placeHtml(shape.label, source, style);
  if (!texts.length) {
    shape.label = fitLabel(shape.label, style.values);
    return;
  }
  const [text] = texts;
  if (shape.label.inside && texts.length === 1 && !text.fill && !text.border) {
    // A single text stays in the shape
    const space = [text.y, text.x, h - text.y - text.h, w - text.x - text.w];
    const insets = text.insets.map((inset, index) => inset + space[index]) as Insets;
    shape.label = placeImages(create(Label, { ...text, x: 0, y: 0, w, h, insets, inside: true }));
  } else {
    // Texts of a drawing are mirrored with it, but labels are not
    const { flip_h, flip_v } = shape.transform;
    for (const item of texts) {
      if (flip_h) item.x = w - item.x - item.w;
      if (flip_v) item.y = h - item.y - item.h;
    }
    shape.texts = [...shape.texts, ...texts];
    shape.label = null;
  }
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
