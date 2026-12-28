/** Where the label of a shape goes, and how much space is around it. */
import { shapeSize, styleNumber, type StyleValues } from "../data/shapes";
import { DEFAULT_FONT_FAMILY } from "../fonts";
import { create, Label, type Insets, type TextParagraph } from "../model/model";
import { parseNumber } from "../numbers";
import { longestWord, measureText, placeImages } from "./label_images";
import { labelInsets } from "../stencil/basic";

/** Space (px) draw.io leaves around a label if the style has no "spacing", and what it adds at the top and bottom. */
const SPACING = 2;
const EXTRA_TOP = 5;
const EXTRA_BOTTOM = 1;

/** How small (%) text that does not fit gets at most. This is the limit of PowerPoint. */
const LEAST_SCALE = 25;
/** Which part of the width to use for it, as lines of PowerPoint may be a little longer. */
const SURE_WIDTH = 0.95;

/** Fonts whose width is known. */
const MEASURED_FONTS = new Set(["helvetica", "arial", "courier new", "courier"]);

type VerticalAlign = Label["vertical_align"];

function readVerticalAlign(style: StyleValues): VerticalAlign {
  // HTML that fills the shape starts at its top
  if (style.overflow === "fill" && (style.html === "1" || style.whiteSpace === "wrap")) return "top";
  const align = (style.verticalAlign ?? "").toLowerCase();
  return align === "top" || align === "bottom" ? align : "middle";
}

/**
 * Where the label is: [-1, 0] left, [1, 0] right, [0, -1] above, [0, 1] below, [0, 0] inside.
 *
 * A label next to the shape gets an area as large as the shape itself, on that side.
 */
export function getLabelSide(style: StyleValues, isImage: boolean): [number, number] {
  const sideways = (style.labelPosition ?? "").toLowerCase();
  const upright = (style.verticalLabelPosition ?? "").toLowerCase();
  const x = sideways === "left" ? -1 : sideways === "right" ? 1 : 0;
  const y = upright === "top" ? -1 : upright === "bottom" ? 1 : 0;
  // Text on top of an image would be hard to read
  return isImage && !x && !y ? [0, 1] : [x, y];
}

/** Space that draw.io leaves around a label. It turns with the text. */
export function getMargins(style: StyleValues, align: string, verticalAlign: VerticalAlign): Insets {
  const [top, left, bottom, right] = getUprightMargins(style, align, verticalAlign);
  return style.horizontal === "0" ? [right, top, left, bottom] : [top, left, bottom, right];
}

/** The space around a label that is not turned. */
function getUprightMargins(style: StyleValues, align: string, verticalAlign: VerticalAlign): Insets {
  if (style.overflow === "fill" || style.overflow === "width") return [0, 0, 0, 0];
  const spacing = styleNumber(style, "spacing", SPACING);
  const [top, left, bottom, right] = ["Top", "Left", "Bottom", "Right"].map((side) =>
    styleNumber(style, `spacing${side}`, 0),
  );
  // Text may be a little wider in PowerPoint. Use the default space, except on the side the
  // text is aligned to, so that lines do not wrap earlier than in draw.io.
  const reserve = Math.max(spacing - SPACING, 0);
  return [
    spacing + top + (verticalAlign === "top" ? EXTRA_TOP : 0),
    (align === "left" ? spacing : reserve) + left,
    spacing + bottom + (verticalAlign === "bottom" ? EXTRA_BOTTOM : 0),
    (align === "right" ? spacing : reserve) + right,
  ];
}

/**
 * What to leave free besides the title of a shape.
 *
 * The label of swimlanes and tables is in their header. shapes.json has the insets of other shapes.
 */
function getTitleInsets(shapeType: string, style: StyleValues, w: number, h: number): Insets {
  if (shapeType === "rectangle" || shapeType === "label") {
    return [0, 0, Math.min(Math.max(styleNumber(style, "footerSize", 0), 0), h), 0];
  }
  if (!["swimlane", "table", "tablerow"].includes(shapeType)) return labelInsets(shapeType, style, w, h);
  const { flipH, flipV, ...upright } = style;
  if (flipH === "1" || flipV === "1") {
    // The header is mirrored, but not its text
    let [top, left, bottom, right] = getTitleInsets(shapeType, upright, w, h);
    if (flipH === "1") [left, right] = [right, left];
    if (flipV === "1") [top, bottom] = [bottom, top];
    return [top, left, bottom, right];
  }
  if (shapeType !== "tablerow" && ["north", "south", "west"].includes(style.direction ?? "")) {
    // The header is turned, but not its text
    const { direction, ...inner } = style;
    const [width, height] = direction === "west" ? [w, h] : [h, w];
    const [top, left, bottom, right] = getTitleInsets(shapeType, inner, width, height);
    if (direction === "south") return [left, bottom, right, top];
    return direction === "west" ? [bottom, right, top, left] : [right, top, left, bottom];
  }
  // Without a header, the label of a swimlane is on its edge, and the one of a table in the middle
  let header = shapeSize(shapeType, style, "startSize");
  if (header <= 0) header = shapeType === "swimlane" && style.fixedHeader !== "0" ? 0 : Infinity;
  if (style.horizontal === "0") return [0, 0, 0, Math.max(w - header, 0)];
  return [0, 0, Math.max(h - header, 0), 0];
}

/** Height of the upper half of the lid of a cylinder. */
export function cylinderLid(shapeType: string, style: StyleValues, h: number): number {
  const size = shapeType === "cylinder3" ? shapeSize("cylinder3", style, "size") : Math.min(40, h / 5);
  return Math.max(0, Math.min(size, h / 2));
}

/** The size (px) of a text that does not wrap, rather too large than too small. */
export function estimateSize(paragraphs: TextParagraph[]): [width: number, height: number] {
  const [width, height] = measureText(paragraphs);
  const isMeasured = paragraphs.every(({ runs }) =>
    runs.every((run) => MEASURED_FONTS.has((run.font_family || DEFAULT_FONT_FAMILY).toLowerCase())));
  return [width * (isMeasured ? 1.01 : 1.2) + 1, height];
}

/**
 * Make the box as wide as its text, but only wider than it was if it can grow. Within it, single
 * paragraphs can be aligned in another way than the whole text, which stays at its place.
 */
function narrow(label: Label, align: string, canGrow = false): void {
  const [top, left, bottom, right] = label.insets;
  let free = label.w - left - right - estimateSize(label.paragraphs)[0] * label.scale;
  if (!canGrow) free = Math.max(free, 0);
  const share = align === "left" ? 0 : align === "right" ? 1 : 0.5;
  label.insets = [top, left + free * share, bottom, right + free * (1 - share)];
}

/** Give a label a box of its own that is as large as its text, so that a line can be drawn around it. */
function detach(label: Label, align: string): void {
  const { paragraphs, scale, insets } = label;
  const space = label.word_wrap ? Math.max(label.w - insets[1] - insets[3], 1) / scale : Infinity;
  let height = measureText(paragraphs, space)[1] * scale;
  if (label.shrink) height = Math.min(height, Math.max(label.h, 1));
  narrow(label, align, !label.word_wrap && !label.shrink);
  const [top, left, bottom, right] = label.insets;
  const share = label.vertical_align === "top" ? 0 : label.vertical_align === "bottom" ? 1 : 0.5;
  label.x += left;
  label.y += top + (label.h - top - bottom - height) * share;
  label.w = Math.max(label.w - left - right, 1);
  label.h = height;
  label.insets = [0, 0, 0, 0];
  label.inside = false;
  [label.fill, label.background] = [label.background, null];
}

/** labelPadding, the space between a text and the edge of its background. One to four numbers, as in CSS. */
function getPadding(style: StyleValues): Insets {
  const texts = (style.labelPadding ?? "").split(/\s+/).filter(Boolean).slice(0, 4);
  const [top = 0, right = top, bottom = top, left = right] = texts.map((text) => Math.max(parseNumber(text) ?? 0, 0));
  return [top, left, bottom, right];
}

/** Make the background of a text that has a box of its own larger than the text, which stays at its place. */
export function padLabel(label: Label, style: StyleValues): Label {
  const insets = getPadding(style);
  if (!insets.some(Boolean) || !(label.fill || label.background || label.border)) return label;
  const [top, left, bottom, right] = insets;
  return placeImages(create(Label, {
    ...label, x: label.x - left, y: label.y - top, w: label.w + left + right, h: label.h + top + bottom, insets,
    fill: label.fill || label.background, background: null,
  }));
}

/**
 * Return the label for a cell of a table, or null if it does not fit. PowerPoint always breaks lines in
 * tables, and makes rows higher if they are too low for their text.
 *
 * The position is the one in the shape that the label belongs to, and the size the one of the cell.
 */
export function fitTableCell(label: Label, x: number, y: number, w: number, h: number): Label | null {
  const [top, left, bottom, right] = [
    label.insets[0] - y, label.insets[1] - x, label.insets[2] - (label.h - y - h), label.insets[3] - (label.w - x - w),
  ].map((inset) => Math.max(inset, 0));
  const isUpright = label.vertical || label.direction.startsWith("vertical");
  const space = isUpright ? h : w - left - right;
  let [length, thickness] = [0, 0];
  for (const paragraph of label.paragraphs) {
    const [width, height] = estimateSize([paragraph]);
    const lines = space > 0 ? Math.ceil(Math.max(width - 4, 1) / space) : 2;
    if (lines > 1 && (isUpright || !label.word_wrap)) return null;
    length = Math.max(length, width - 4);
    thickness += height * lines;
  }
  const free = h - (isUpright ? length : thickness);
  if (free < 0 || (isUpright && thickness > w)) return null;
  const scale = top + bottom > 0 ? Math.min(free / (top + bottom), 1) : 1;
  return placeImages(create(Label, {
    ...label, x: 0, y: 0, w, h, scale: 1, insets: [top * scale, left, bottom * scale, right],
  }));
}

/** Place the text of a shape of the given size. */
export function buildLabel(
  paragraphs: TextParagraph[], shapeType: string, style: StyleValues, w: number, h: number,
  isImage: boolean, wordWrap: boolean, background: string | null,
): Label {
  const given = (style.align ?? "").toLowerCase();
  const align = given === "left" || given === "right" ? given : "center";
  const [sideX, sideY] = getLabelSide(style, isImage);
  const label = create(Label, {
    paragraphs, x: sideX * w, y: sideY * h, w, h, word_wrap: wordWrap, background,
    vertical_align: readVerticalAlign(style), vertical: style.horizontal === "0",
  });
  if (sideX || sideY) {
    // The label of an image goes right below it, even if the style centers it on the image
    if (sideY > 0 && (style.verticalLabelPosition ?? "").toLowerCase() !== "bottom") label.vertical_align = "top";
    label.inside = false;
    label.insets = getMargins(style, align, label.vertical_align);
    if (label.vertical && sideY) label.y = -label.y; // draw.io turns the text around the shape, but only up and down
  } else {
    placeInside(label, shapeType, style, align);
  }
  return label;
}

/** Return a label whose box is as large as its text and at the same place, even if there was no space for it. */
export function shrinkToText(label: Label, align: string, [textW, h]: [w: number, h: number]): Label {
  const [top, left, bottom, right] = label.insets;
  const w = label.word_wrap ? label.w - left - right : textW;
  const xShare = align === "left" ? 0 : align === "right" ? 1 : 0.5;
  const yShare = label.vertical_align === "top" ? 0 : label.vertical_align === "bottom" ? 1 : 0.5;
  return placeImages(create(Label, {
    ...label, w, h, insets: [0, 0, 0, 0], x: label.x + left + (label.w - left - right - w) * xShare,
    y: label.y + top + (label.h - top - bottom - h) * yShare,
  }));
}

/** Whether an area of a shape has some of the text of its label. Measured with some reserve. */
export function findText(label: Label): [x: number, y: number, w: number, h: number] {
  const { paragraphs, scale, vertical, word_wrap: canWrap, insets: [top, left, bottom, right] } = label;
  const [spaceX, spaceY] = [label.w - left - right, label.h - top - bottom];
  let [size, shares] = [[spaceX, spaceY], [0.5, 0.5]];
  if (!label.direction.startsWith("vertical")) {
    const { align } = paragraphs[0];
    const isMixed = paragraphs.some((paragraph) => paragraph.align !== align);
    const along = isMixed ? 0.5 : align === "left" ? 0 : align === "right" ? 1 : 0.5;
    const across = label.vertical_align === "top" ? 0 : label.vertical_align === "bottom" ? 1 : 0.5;
    const length = vertical ? spaceY : spaceX;
    let textW = estimateSize(paragraphs)[0] * scale;
    if (canWrap) textW = Math.min(textW, Math.max(length, 1));
    else if (isMixed) textW = Math.max(textW, length);
    const textH = measureText(paragraphs, canWrap ? Math.max(length, 1) / scale : Infinity)[1] * scale;
    // The lines of vertical text start at the bottom
    [size, shares] = vertical ? [[textH, textW], [across, 1 - along]] : [[textW, textH], [along, across]];
  }
  return [
    label.x + left + (spaceX - size[0]) * shares[0], label.y + top + (spaceY - size[1]) * shares[1], size[0], size[1],
  ];
}

/** Whether an area of a shape has some of the text of its label. */
export function isTextWithin(label: Label, x: number, y: number, w: number, h: number): boolean {
  const [textX, textY, textW, textH] = findText(label);
  return textX < x + w && x < textX + textW && textY < y + h && y < textY + textH;
}

/** PowerPoint ignores the margins above the first line and below the last one, so add them to the insets. */
function keepMargins(label: Label): void {
  const { paragraphs, vertical_align: align, insets: [top, left, bottom, right] } = label;
  if (!paragraphs.length || label.direction.startsWith("vertical")) return;
  let above = paragraphs[0].space_before_pt / 0.75;
  let below = (paragraphs[paragraphs.length - 1].space_after_pt ?? 0) / 0.75;
  // In the middle, only the difference moves the text
  if (align === "middle") [above, below] = [Math.max(above - below, 0), Math.max(below - above, 0)];
  else if (align === "top") below = 0;
  else above = 0;
  label.insets = label.vertical ? [top, left + above, bottom, right + below] : [top + above, left, bottom + below, right];
}

/** Make a text so small that nothing of it sticks out of its shape. Text in one line gets more if that helps. */
function shrink(label: Label): void {
  const { paragraphs, word_wrap: canWrap, insets: [top, left, bottom, right] } = label;
  let [w, h] = [label.w - left - right, label.h - top - bottom];
  if (label.vertical || label.direction.startsWith("vertical")) [w, h] = [h, w];
  if (Math.min(w, h) <= 0 || paragraphs.some(({ runs }) => runs.some(({ image }) => image))) return;
  // draw.io shows most of a line of which less than half is cut off
  const [, line] = measureText(paragraphs.slice(-1));
  const word = canWrap ? 0 : longestWord(paragraphs);
  for (let percent = 100; percent >= LEAST_SCALE; percent -= 5) {
    label.scale = percent / 100;
    const space = (percent === 100 ? w : w * SURE_WIDTH) / label.scale;
    for (const wraps of canWrap ? [true] : [false, true]) {
      const [width, height] = measureText(paragraphs, wraps ? space : Infinity);
      // The space around the text may be used, too
      const fits = wraps ? word <= space : width * label.scale <= w + 2 * SPACING;
      const rest = percent === 100 && wraps === canWrap ? line / 2 : 0;
      if (fits && height * label.scale <= h + 2 * SPACING + rest) {
        label.word_wrap = wraps;
        return;
      }
    }
  }
}

/** Adjust a label whose format is complete to how PowerPoint aligns text. */
export function fitLabel(label: Label, style: StyleValues): Label {
  keepMargins(label);
  if (label.shrink) shrink(label);
  if (label.vertical || style.overflow === "fill" || style.overflow === "width") return placeImages(label);
  const given = (style.align ?? "").toLowerCase();
  const align = given === "left" || given === "right" ? given : "center";
  if (label.direction.startsWith("vertical")) {
    // Lines run downwards, so what is on the left or right depends on the side they start from
    const starts = label.direction === "vertical-rl" ? "right" : "left";
    const along = label.vertical_align === "top" ? "left" : label.vertical_align === "bottom" ? "right" : "center";
    for (const paragraph of label.paragraphs) if (paragraph.align === align) paragraph.align = along;
    label.vertical_align = align === "center" ? "middle" : align === starts ? "top" : "bottom";
  } else if (label.border || (label.background && getPadding(style).some(Boolean))) {
    detach(label, align);
    return padLabel(placeImages(label), style);
  } else if (label.paragraphs.some((paragraph) => paragraph.align !== align)) {
    narrow(label, align);
  }
  return placeImages(label);
}

function placeInside(label: Label, shapeType: string, style: StyleValues, align: string): void {
  const { w, h } = label;
  const margins = getMargins(style, align, label.vertical_align);
  const free = getTitleInsets(shapeType, style, w, h);
  label.insets = margins.map((margin, index) => margin + free[index]) as Insets;
  label.shrink = (style.overflow ?? "").toLowerCase() === "hidden";
}
