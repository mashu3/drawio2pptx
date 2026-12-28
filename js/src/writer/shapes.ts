/** Adds shapes to slides. */
import type { ConversionConfig } from "../config";
import type { Point } from "../geom/polyline";
import { rotate } from "../geom/perimeter";
import { EMU_PER_PX, MAX_EMU, pxToEmu } from "../geom/units";
import type { ConversionLogger } from "../logger";
import { ImageLoader } from "../media/image_utils";
import {
  create, InlineImage, ShapeElement, Style, Label, SHAPE_FILL, Transform, type Insets,
} from "../model/model";
import { round } from "../numbers";
import { addLine } from "./connectors";
import { presetNode, type Drawn, type Frame, type Slide } from "./slide";
import { sketchLine } from "./sketch";
import { emptyText, isWebLink, writeLabel } from "./text";
import { textAreaInsets } from "./text_area";
import { commandNode, geometryNode, partlyFilledBox, writeVectorPart } from "./vector_shape";
import { el, fillNode, lineNode, shadowNode, shapeFillNode, type XmlNode } from "./xml";

/** Of images that are drawn for a slide, of which only a part is visible (px). */
const MAX_CUT_SIZE = 4096;

function nameOf(kind: string, id: string | null, suffix = ""): string | null {
  return id ? `drawio2pptx:${kind}:${id}${suffix}` : null;
}

function frameOf(x: number, y: number, w: number, h: number): Frame {
  return { x: pxToEmu(x), y: pxToEmu(y), w: pxToEmu(w), h: pxToEmu(h) };
}

/** Add a label in a text box of its own. The position is the one of the element that the label belongs to. */
export function addTextBox(
  slide: Slide, name: string | null, label: Label, x: number, y: number, config: ConversionConfig, rotation = 0,
): void {
  const frame = { ...frameOf(x + label.x, y + label.y, label.w, label.h), rotation };
  slide.addTextBox(name, frame, ...textBoxLook(slide, label, config));
}

function textBoxLook(
  slide: Slide, label: Label, config: ConversionConfig,
): [fill: XmlNode, line: XmlNode, text: XmlNode] {
  const { border, border_width: width, border_dash: dash } = label;
  // The dashes of browsers
  const pattern = !dash ? [] : dash === "dotted" ? [1, 1] : width < 3 ? [3, 2] : [2, 1];
  const line = border
    ? lineNode(create(Style, {
      stroke: border, stroke_width: width, stroke_opacity: label.opacity, dash, dash_pattern: pattern,
    }))
    : el("a:ln", {}, el("a:noFill"));
  return [fillNode(label.fill, label.opacity), line, writeLabel(label, slide, config, null)];
}

/** The new position of a box that turns around the center of an area (degrees, clockwise). */
export function rotateWith(
  [x, y]: Point, [w, h]: [number, number], [areaW, areaH]: [number, number], angle: number,
): Point {
  const turn = (angle * Math.PI) / 180;
  const [dx, dy] = [x + w / 2 - areaW / 2, y + h / 2 - areaH / 2];
  return [
    areaW / 2 + dx * Math.cos(turn) - dy * Math.sin(turn) - w / 2,
    areaH / 2 + dx * Math.sin(turn) + dy * Math.cos(turn) - h / 2,
  ];
}

/** Whether the header of a swimlane has another fill than its body, so that it is a freeform. */
function hasTwoFills({ header, style }: ShapeElement): boolean {
  return header !== null && (style.fill !== header.body_fill || Boolean(style.fill && style.gradient_color));
}

/** Whether the only drawing of a shape, or the one behind all others, has a fill that nothing shines through. */
function isCovering(shape: ShapeElement): boolean {
  const { style, parts: [part] } = shape;
  if (!part) return Boolean(style.fill) && style.fill_opacity >= 1; // The text of a swimlane is on its header
  const isFilled = part.fill !== null && (part.fill !== SHAPE_FILL || style.fill !== null);
  const fading = part.gradient ? Math.min(part.gradient.start_opacity, part.gradient.end_opacity) : 1;
  return isFilled && style.fill_opacity * part.fill_alpha * fading >= 1;
}

function isVisible({ parts, style, header }: ShapeElement): boolean {
  return Boolean(parts.length || style.fill || style.stroke || header?.body_fill);
}

/** Whether PowerPoint would give the text of a shape a shadow too, as it does unless a fill covers it. */
function shadesText(shape: ShapeElement): boolean {
  // Of several parts, only the first one has a shadow, and only the last one has the text
  if (!shape.style.shadow || shape.parts.length > 1) return false;
  return isVisible(shape) && !isCovering(shape);
}

/** What the PowerPoint shape keeps free around its text. Freeforms use their whole bounds. */
function getOwnInsets(shape: ShapeElement): Insets {
  if (shape.parts.length || hasTwoFills(shape)) return [0, 0, 0, 0];
  return textAreaInsets(shape.preset, shape.adjustments, shape.w, shape.h);
}

/** Writes shapes with their label, image and additional lines. */
export class ShapeWriter {
  private readonly images: ImageLoader;

  constructor(private readonly config: ConversionConfig, private readonly logger: ConversionLogger) {
    this.images = new ImageLoader(config);
  }

  /** Add a shape to a slide. Returns what connectors should be attached to. */
  async add(slide: Slide, item: ShapeElement): Promise<Drawn | null> {
    const { label, picture, transform, style } = item;
    const isFramed = Boolean(picture?.framed);
    const shape = isFramed ? create(ShapeElement, { ...item, style: create(Style, { ...style, stroke: null }) }) : item;
    if (shape.w <= 0 || shape.h <= 0) return null;
    if (shape.preset === "line" || shape.preset === "upright-line") {
      addMiddleLine(slide, shape);
      // Lines cannot have text in PowerPoint, so it gets its own box
      if (label) await this.addLabelBox(slide, shape, label, "shape-label");
      return null;
    }

    // Mirroring a shape in PowerPoint mirrors its text too, so the label needs its own box
    const isApart = transform.flip_h || transform.flip_v || shadesText(shape);
    const text = label?.inside && !isApart ? writeLabel(label, slide, this.config, getOwnInsets(shape)) : emptyText();
    const frame: Frame = {
      ...frameOf(shape.x, shape.y, shape.w, shape.h),
      rotation: transform.rotation, flipH: transform.flip_h, flipV: transform.flip_v,
    };
    const coveredBy = picture?.covered_by ?? 0;
    let result: Drawn;
    if (coveredBy) {
      const count = shape.parts.length - coveredBy;
      result = addParts(slide, create(ShapeElement, { ...shape, parts: shape.parts.slice(0, count) }), frame, emptyText());
      await this.addPicture(slide, shape);
      addParts(slide, create(ShapeElement, { ...shape, parts: shape.parts.slice(count) }), frame, text, count);
    } else {
      result = shape.parts.length ? addParts(slide, shape, frame, text) : addPreset(slide, shape, frame, text);
    }
    if (shape.header?.line && shape.style.stroke) addDivider(slide, shape);

    if (picture && !coveredBy) {
      const added = await this.addPicture(slide, shape);
      if (added && picture.w === shape.w && picture.h === shape.h && !picture.rotation) result = added;
    }
    if (isFramed) {
      // The border is in front of the image
      const look = create(Style, { ...style, fill: null, gradient_color: null, fill_pattern: null, shadow: null });
      addPreset(slide, create(ShapeElement, { ...shape, header: null, style: look }), frame, emptyText(), "image-border");
    }
    for (const [index, part] of shape.texts.entries()) await this.addPartText(slide, shape, part, index);
    if (label && (isApart || !label.inside)) {
      await this.addLabelBox(slide, shape, label, label.inside ? "shape-text-overlay" : "shape-label");
    } else if (label) {
      await this.addLabelImages(slide, label, shape, transform.rotation, [shape.w, shape.h]);
    }
    return result;
  }

  /** Add a text that is part of the drawing of a shape. Its place is mirrored with the shape. */
  private async addPartText(slide: Slide, shape: ShapeElement, text: Label, index: number): Promise<void> {
    const { flip_h: flipH, flip_v: flipV } = shape.transform;
    const x = flipH ? shape.w - text.x - text.w : text.x;
    const y = flipV ? shape.h - text.y - text.h : text.y;
    await this.addLabelBox(slide, shape, create(Label, { ...text, x, y }), "shape-text", index ? `:${index}` : "");
  }

  /** Add a text of a shape in a box of its own. It turns with the shape, but is never mirrored. */
  private async addLabelBox(
    slide: Slide, shape: ShapeElement, label: Label, kind: string, suffix = "",
  ): Promise<void> {
    const { rotation } = shape.transform;
    const area: [number, number] = [shape.w, shape.h];
    const [x, y] = rotation % 360 ? rotateWith([label.x, label.y], [label.w, label.h], area, rotation) : [label.x, label.y];
    const frame = { ...frameOf(shape.x + x, shape.y + y, label.w, label.h), rotation: rotation + label.rotation };
    slide.addTextBox(nameOf(kind, shape.id, suffix), frame, ...textBoxLook(slide, label, this.config));
    await this.addLabelImages(slide, label, shape, rotation, area);
  }

  /**
   * Put the images of a label on the spaces for them. The label belongs to an element at the given position.
   * The rotation and size are the ones of this element, if the label turns with it.
   */
  async addLabelImages(
    slide: Slide, label: Label, { id, link, x, y }: Pick<ShapeElement, "id" | "link" | "x" | "y">,
    rotation = 0, area: [number, number] = [0, 0],
  ): Promise<void> {
    const runs = label.paragraphs.flatMap((paragraph) => paragraph.runs).filter((run) => run.image);
    for (const [index, run] of runs.entries()) {
      const image = run.image!;
      const { w, h } = image;
      let position: Point = [label.x + image.x, label.y + image.y];
      if (rotation) position = rotateWith(position, [w, h], area, rotation);
      const shape = create(ShapeElement, {
        id, x: x + position[0], y: y + position[1], w, h,
        transform: create(Transform, { rotation: label.vertical ? rotation - 90 : rotation }),
        picture: create(InlineImage, { ...image, x: 0, y: 0 }),
      });
      const isLinked = run.link && isWebLink(run.link) && !link;
      await this.addPicture(slide, shape, "label-image", index ? `:${index}` : "", isLinked ? run.link : null);
    }
  }

  private async addPicture(
    slide: Slide, shape: ShapeElement, kind = "shape-image", suffix = "", link: string | null = null,
  ): Promise<Drawn | null> {
    const { source, stretch, opacity, crop, clip, rotation: turn } = shape.picture!;
    let { w, h } = shape.picture!;
    let { rotation, flip_h: flipH, flip_v: flipV } = shape.transform;
    let x = flipH ? shape.w - shape.picture!.x - w : shape.picture!.x;
    let y = flipV ? shape.h - shape.picture!.y - h : shape.picture!.y;
    if (rotation) [x, y] = rotateWith([x, y], [w, h], [shape.w, shape.h], rotation);
    if (turn % 180) {
      // It is turned around its center, together with how it is mirrored
      [x, y] = [x + (w - h) / 2, y + (h - w) / 2];
      [w, h, flipH, flipV] = [h, w, flipV, flipH];
    }
    rotation += turn;
    // The shadow of draw.io is the one of everything that a shape shows
    const shadow = shape.style.fill ? null : shape.style.shadow;
    const frame = { ...frameOf(shape.x + x, shape.y + y, w, h), rotation, flipH, flipV };
    const isCut = crop.some(Boolean) || clip.length > 0;
    // The size of the whole image, of which the shape shows a part
    const full = [frame.w / (1 - crop[0] - crop[2]), frame.h / (1 - crop[1] - crop[3])];
    const detail = isCut ? Math.min(1, (MAX_CUT_SIZE * EMU_PER_PX) / Math.max(...full, 1)) : 1;
    const [fullW, fullH] = full.map((length) => Math.trunc((length * detail) / EMU_PER_PX));
    // Only icons in shapes keep the aspect ratio of their size and are stretched together with it
    const fillsArea = !stretch || shape.picture instanceof InlineImage;
    const image = await this.images.load(source, [fullW, fullH], fillsArea);
    if (!image) {
      const name = source.startsWith("data:") ? `${source.slice(0, 40)}...` : source;
      this.logger.warn(`Image could not be loaded and was left out: ${name}`);
      return null;
    }
    const isFitted = Boolean(image.size?.[0] && image.size[1]) && !stretch;
    if (isCut) {
      const scale = isFitted ? Math.min(full[0] / image.size![0], full[1] / image.size![1]) : 0;
      const margins = full.map((length, index) => (isFitted ? (length - image.size![index] * scale) / 2 : 0));
      // What is cut off, as shares of the image without its margins. It is negative where they are visible
      const cuts = crop.map((share, index) => {
        const [length, margin] = [full[index % 2], margins[index % 2]];
        return round(((share * length - margin) / (length - 2 * margin)) * 100000);
      });
      const outline = clip.length ? geometryNode(clip.map(commandNode), frame.w, frame.h, true) : null;
      return slide.addPicture(nameOf(kind, shape.id, suffix), frame, image, opacity, link, cuts, outline, shadow);
    }
    if (isFitted) {
      const scale = Math.min(frame.w / image.size![0], frame.h / image.size![1]);
      const [width, height] = image.size!.map((length) => round(length * scale));
      frame.x = Math.min(frame.x + Math.floor((frame.w - width) / 2), MAX_EMU);
      frame.y = Math.min(frame.y + Math.floor((frame.h - height) / 2), MAX_EMU);
      [frame.w, frame.h] = [width, height];
    }
    return slide.addPicture(nameOf(kind, shape.id, suffix), frame, image, opacity, link, [], null, shadow);
  }
}

/** Add a line through the middle of an area. */
function addMiddleLine(slide: Slide, { id, x, y, w, h, style, preset, transform }: ShapeElement): void {
  const center: Point = [x + w / 2, y + h / 2];
  const ends: Point[] = preset === "line" ? [[x, center[1]], [x + w, center[1]]] : [[center[0], y], [center[0], y + h]];
  const [start, end] = ends.map((point) => rotate(point, transform.rotation, center));
  addLine(slide, nameOf("line", id), start, end, style);
}

/** Add one of PowerPoint's own shapes. */
function addPreset(slide: Slide, shape: ShapeElement, frame: Frame, text: XmlNode, kind = "shape"): Drawn {
  const { preset, style, header } = shape;
  const isNumbered = shape.adjustments.length > 1; // adj1, adj2 and so on, or a single adj
  const guides = Object.fromEntries(shape.adjustments.map((value, index) => [
    isNumbered ? `adj${index + 1}` : "adj", Math.trunc(value * 100000),
  ]));
  if (preset === "hexagon") guides.vf = 115470; // The height, which python-pptx also writes
  let isBodyBehind = false;
  let look = [presetNode(preset, guides), shapeFillNode(style, 1, [shape.w, shape.h], preset)];
  if (hasTwoFills(shape)) {
    const bodyFill = header!.body_fill;
    // Without a fill of its own, the header would show the shadow of the body and of the text
    isBodyBehind = Boolean(style.fill && bodyFill && style.shadow) && style.fill_opacity >= 1;
    if (isBodyBehind) {
      const bodyStyle = create(Style, {
        ...style, fill: bodyFill, fill_pattern: header!.body_pattern, gradient_color: null, stroke: null,
      });
      addPreset(slide, create(ShapeElement, { ...shape, header: null, style: bodyStyle }), frame, emptyText(), "swimlane-body");
    } else if (style.fill && bodyFill) {
      // The background of the header is a shape of its own, because the body has another color
      slide.addShape(nameOf("swimlane-header", shape.id), frame, null, [
        ...partlyFilledBox(shape, frame, true, false), lineNode(create(Style, {})), shadowNode(null),
      ], emptyText());
    }
    look = partlyFilledBox(shape, frame, isBodyBehind || !bodyFill);
  }
  return slide.addShape(nameOf(kind, shape.id), frame, preset, sketchLine([
    ...look,
    lineNode(style),
    shadowNode(isVisible(shape) && !isBodyBehind ? style.shadow : null),
  ], frame, style), text);
}

/**
 * Draw the parts of a shape as freeforms, grouped if there is more than one. The last one has the
 * text, because it is in front of the others. They are numbered from the start, if others are behind
 * the image of the shape.
 */
function addParts(slide: Slide, { id, parts, style }: ShapeElement, frame: Frame, text: XmlNode, start = 0): Drawn {
  const last = parts.length - 1;
  const add = (): Drawn => {
    const drawn = parts.map((part, position) => {
      const index = start + position;
      const name = index ? nameOf("shape-part", id, `:${index}`) : nameOf("shape", id);
      // Every part has the full size of the shape, so all stay in place when they are rotated or flipped
      const properties = [
        ...writeVectorPart(part, style, frame.w, frame.h), shadowNode(index ? null : style.shadow),
      ];
      const look = part.stroke ? sketchLine(properties, frame, style) : properties;
      return slide.addShape(name, frame, null, look, position === last ? text : emptyText());
    });
    return drawn[0];
  };
  return parts.length > 1 ? slide.addGroup(nameOf("shape-group", id, start ? `:${start}` : ""), frame, add) : add();
}

/** Draw the line between the header of a swimlane and its body. */
function addDivider(slide: Slide, { id, header, style, x, y, w, h, transform }: ShapeElement): void {
  const { size, horizontal } = header!;
  const lineX = x + (transform.flip_h ? w - size : size);
  const lineY = y + (transform.flip_v ? h - size : size);
  const ends: Point[] = horizontal ? [[x, lineY], [x + w, lineY]] : [[lineX, y], [lineX, y + h]];
  const [start, end] = ends.map((point) => rotate(point, transform.rotation, [x + w / 2, y + h / 2]));
  addLine(slide, nameOf("swimlane-divider", id), start, end, create(Style, {
    stroke: style.stroke, stroke_width: style.stroke_width, stroke_opacity: style.stroke_opacity,
    dash: style.dash, dash_pattern: style.dash_pattern, sketch: style.sketch,
  }));
}
