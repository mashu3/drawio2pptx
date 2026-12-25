/** Where the label of a shape goes, and how much space is around it. */
import { shapeSize, styleNumber, type StyleValues } from "../data/shapes";
import { create, Label, type Insets, type TextParagraph } from "../model/model";

/** Space (px) draw.io leaves around a label if the style has no "spacing", and what it adds at the top and bottom. */
const SPACING = 2;
const EXTRA_TOP = 5;
const EXTRA_BOTTOM = 1;

type VerticalAlign = Label["vertical_align"];

function readVerticalAlign(style: StyleValues): VerticalAlign {
  const align = (style.verticalAlign ?? "").toLowerCase();
  return align === "top" || align === "bottom" ? align : "middle";
}

/**
 * Where the label is: [-1, 0] left, [1, 0] right, [0, -1] above, [0, 1] below, [0, 0] inside.
 *
 * A label next to the shape gets an area as large as the shape itself, on that side.
 */
function getLabelSide(style: StyleValues, isImage: boolean): [number, number] {
  const sideways = (style.labelPosition ?? "").toLowerCase();
  const upright = (style.verticalLabelPosition ?? "").toLowerCase();
  const x = sideways === "left" ? -1 : sideways === "right" ? 1 : 0;
  const y = upright === "top" ? -1 : upright === "bottom" ? 1 : 0;
  // Text on top of an image would be hard to read
  return isImage && !x && !y ? [0, 1] : [x, y];
}

/** Space that draw.io leaves around a label. */
function getMargins(style: StyleValues, align: string, verticalAlign: VerticalAlign): Insets {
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
 * The label of swimlanes, tables, UML lifelines and UML frames is in their header, and
 * boundedLbl=1 keeps labels off the lid of a cylinder, the wave of a document and the tab of a folder.
 */
function getTitleInsets(shapeType: string, style: StyleValues, w: number, h: number): Insets {
  const size = (key: string) => shapeSize(shapeType, style, key);
  let [width, height, top, bottom, left] = [w, h, 0, 0, 0];
  if (["swimlane", "table", "tablerow"].includes(shapeType)) {
    if (style.horizontal === "0") width = size("startSize") || width;
    else height = size("startSize") || height;
  } else if (shapeType === "umllifeline") {
    height = size("size");
  } else if (shapeType === "umlframe") {
    [width, height] = [size("width"), size("height")];
  } else if (style.boundedLbl === "1") {
    if (shapeType === "document") {
      bottom = h * size("size");
    } else if (shapeType === "cylinder3") {
      top = size("size") * (style.lid === "0" ? 1 : 2);
      bottom = top * 0.15;
    } else if (shapeType === "folder") {
      // The defaults differ from the ones that draw.io draws the tab with
      const [tabWidth, tabHeight] = [styleNumber(style, "tabWidth", 15), styleNumber(style, "tabHeight", 15)];
      if (style.labelInHeader === "1") {
        [width, height] = [tabWidth, tabHeight];
        left = style.tabPosition === "left" ? 0 : Math.max(w - width, 0);
      } else {
        top = tabHeight;
      }
    }
  }
  return [top, left, Math.max(h - height, 0) + bottom, Math.max(w - width, 0) - left];
}

/** Height of the upper half of the lid of a cylinder. */
export function cylinderLid(style: StyleValues, h: number): number {
  return Math.max(0, Math.min(shapeSize("cylinder3", style, "size"), h / 2));
}

/** What the PowerPoint shape itself keeps free above and below its text. */
function getPresetInsets(shapeType: string, style: StyleValues, h: number): [top: number, bottom: number] {
  if (shapeType === "cylinder3") return [2 * cylinderLid(style, h), cylinderLid(style, h)];
  return shapeType === "document" ? [0, h * (1 - 17322 / 21600)] : [0, 0];
}

/** Place the text of a shape of the given size. */
export function buildLabel(
  paragraphs: TextParagraph[], shapeType: string, style: StyleValues, w: number, h: number,
  isImage: boolean, wordWrap: boolean, background: string | null,
): Label {
  const { align } = paragraphs[0];
  const [sideX, sideY] = getLabelSide(style, isImage);
  const label = create(Label, {
    paragraphs, x: sideX * w, y: sideY * h, w, h, word_wrap: wordWrap, background,
    vertical_align: readVerticalAlign(style),
  });
  if (sideX || sideY) {
    // The label of an image goes right below it, even if the style centers it on the image
    if (sideY > 0 && (style.verticalLabelPosition ?? "").toLowerCase() !== "bottom") label.vertical_align = "top";
    label.inside = false;
    label.insets = getMargins(style, align, label.vertical_align);
    return label;
  }
  const margins = getMargins(style, align, label.vertical_align);
  const free = getTitleInsets(shapeType, style, w, h);
  const [ownTop, ownBottom] = getPresetInsets(shapeType, style, h);
  label.insets = [
    margins[0] + free[0] - ownTop, margins[1] + free[1], margins[2] + free[2] - ownBottom, margins[3] + free[3],
  ];
  label.vertical = style.horizontal === "0";
  label.shrink = (style.overflow ?? "").toLowerCase() === "hidden";
  if (label.shrink) label.insets = label.insets.map((value) => Math.max(value, 0)) as Insets;
  return label;
}
