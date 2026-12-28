/**
 * Intermediate model: what to draw on each slide.
 *
 * It is the same as the one of the Python version, see spec/model.schema.json, so the names are the ones
 * of its JSON form. All lengths are in px, colors are RRGGBB, and null means "no color".
 */
import type { Point } from "../geom/polyline";

/** Colors of a VectorPart that stand for the fill and stroke of its shape. */
export const SHAPE_FILL = "shape-fill";
/** White that fades out towards the bottom. */
export const GLASS_FILL = "glass";
export const SHAPE_STROKE = "shape-stroke";

/** Text with the same format. */
export class TextRun {
  text = "";
  font_family: string | null = null;
  font_size: number | null = null; // px as in draw.io, 12 if null
  font_color: string | null = null; // Black if null
  bold = false;
  italic = false;
  underline = false;
  strike = false;
  baseline = 0; // Superscript (positive) or subscript (negative), in percent of the font size
  link: string | null = null;
  background: string | null = null;
  letter_spacing = 0; // px
  language: string | null = null; // Of East Asian text, such as "ja-JP"
  formula: string | null = null; // In MathML. The text is its source
  image: InlineImage | null = null; // Drawn on top of the text, which is a space of the same size
}

export type BulletStyle =
  "bullet" | "circle" | "square" | "number" | "lower-alpha" | "upper-alpha" | "lower-roman" | "upper-roman";

/** A line of a label, before wrapping. */
export class TextParagraph {
  runs: TextRun[] = [];
  align: "left" | "center" | "right" | "justify" = "center";
  bullet_style: BulletStyle | null = null; // Only for the first line of a list item
  bullet_number = 1;
  list_level = 0; // Nesting depth, 0 outside lists
  space_after_pt: number | null = null;
  space_before_pt = 0;
  indent = 0; // px
  line_spacing = 1; // Relative to normal lines
  line_height: number | null = null; // px, instead of the line spacing
  rule = false; // A horizontal line instead of text
}

/** top, left, bottom, right */
export type Insets = [number, number, number, number];

/** Text and the box it is in. The position counts from the top left of the element. */
export class Label {
  paragraphs: TextParagraph[] = [];
  x = 0;
  y = 0;
  w = 0;
  h = 0;
  inside = true; // The text belongs to the shape itself. Otherwise it has a box of its own
  insets: Insets = [0, 0, 0, 0];
  vertical_align: "top" | "middle" | "bottom" = "middle";
  word_wrap = true;
  shrink = false; // Make the text smaller if it does not fit
  scale = 1; // How much smaller it has to be
  vertical = false; // Turned counterclockwise by 90 degrees
  rotation = 0; // Of the box, in addition to the one of the shape (degrees, clockwise)
  background: string | null = null;
  fill: string | null = null; // Of the box, if it is not the one of the shape
  border: string | null = null; // Color of a line around the box
  border_width = 1;
  border_dash: "dashed" | "dotted" | null = null;
  opacity = 1;
  shadow: Shadow | null = null;
  direction: "ltr" | "rtl" | "vertical-rl" | "vertical-lr" = "ltr";
}

/** Rotation (degrees, clockwise) and mirroring around the center. */
export class Transform {
  rotation = 0;
  flip_h = false;
  flip_v = false;
}

/** Shadow behind a shape or connector. */
export class Shadow {
  color = "000000";
  dx = 2;
  dy = 3;
  blur = 2;
  opacity = 0.25;
}

/** How shapes and connectors are painted. */
export class Style {
  fill: string | null = null;
  gradient_color: string | null = null; // Color at the end of a gradient that starts with the fill
  gradient_direction: string | null = null; // north, south, east, west or radial
  fill_pattern: string | null = null; // Hatching instead of a plain fill, named as in draw.io
  stroke: string | null = null;
  stroke_width = 1;
  dash: string | null = null; // Dash pattern, named as in draw.io
  dash_pattern: number[] = []; // Its dashes and gaps in turn, in line widths
  line_cap: "round" | "square" | null = null;
  line_join: "round" | "bevel" | "miter" | null = null;
  sketch = false; // Whether lines look as if drawn by hand
  fill_opacity = 1; // 0 to 1
  stroke_opacity = 1;
  shadow: Shadow | null = null;
}

/** An image on a shape. The position counts from the top left of the shape. */
export class Picture {
  source = ""; // data URI, URL or path
  x = 0;
  y = 0;
  w = 0;
  h = 0;
  stretch = false; // Fill the area, instead of fitting into it with the same aspect ratio
  opacity = 1;
  rotation = 0; // Quarter turns of the image within its area (degrees, clockwise)
  framed = false; // The line of the shape is in front of the image
  covered_by = 0; // How many parts of the shape, counted from the last one, are in front of the image
  crop: Insets = [0, 0, 0, 0]; // Hidden at the left, top, right and bottom (0 to 1), before it is turned
  clip: Command[] = []; // Outline of the visible part, as in VectorPart. A box if empty
}

/** An image in a text. The position counts from the top left of the box of its label. */
export class InlineImage extends Picture {
  rise = 0; // From the baseline of the text to the top of the image
}

/** Header of a swimlane. The fill of the shape is the one of the header. */
export class Header {
  size = 0;
  horizontal = true; // At the top. Otherwise it is on the left
  line = true; // Draw a line below the header
  body_fill: string | null = null;
  body_pattern: string | null = null; // Hatching (draw.io name)
}

export type Command = ["M" | "L", number, number] | ["C", number, number, number, number, number, number] | ["Z"];

/** How the fill of a part changes into another color. */
export class Gradient {
  color = ""; // At its end. It starts with the fill
  direction = "south"; // Towards its end: north, south, east or west
  start_opacity = 1;
  end_opacity = 1;
}

/**
 * A path painted with one fill and stroke, relative to the top left of the shape.
 * Colors are RRGGBB, SHAPE_FILL, SHAPE_STROKE, GLASS_FILL, or null for no paint.
 */
export class VectorPart {
  commands: Command[] = [];
  fill: string | null = null;
  stroke: string | null = null;
  stroke_width = 1;
  dashed = false;
  fill_alpha = 1;
  stroke_alpha = 1;
  gradient: Gradient | null = null;
  pattern: string | null = null; // Hatching instead of a plain fill, named as in draw.io
}

/** Arrowhead at the end of a connector. */
export class Arrow {
  type = ""; // Named as in draw.io
  filled = true;
  pattern: string | null = null; // Hatching instead of a plain fill, named as in draw.io
  size: number | null = null;
  fill: string | null = null; // The color of the line if null
  stroke: string | null = null; // The color of the line if null
  fill_opacity: number | null = null; // 0 to 1. The one of the line if null
  line_width: number | null = null; // Its shape is for a line of this width, if it is not the one of the line
}

/** A shape. It looks like its parts or, if there are none, like the preset. */
export class ShapeElement {
  readonly type = "shape";
  id: string | null = null;
  link: string | null = null; // URL, or data:page/id, and the id of a page
  description: string | null = null; // Alternative text
  x = 0;
  y = 0;
  w = 0;
  h = 0;
  preset = "rect"; // Name of a PowerPoint shape (DrawingML), "line" or "upright-line"
  adjustments: number[] = []; // Adjustments of the preset, as fractions
  parts: VectorPart[] = [];
  texts: Label[] = []; // Texts that the parts contain, besides the label
  transform = new Transform();
  style = new Style();
  label: Label | null = null;
  picture: Picture | null = null;
  header: Header | null = null;
}

/** A cell of a table, or several that are merged into one. The lines around it have no fill. */
export class TableCell {
  row = 0;
  column = 0;
  row_span = 1;
  column_span = 1;
  style = new Style(); // Only the fill
  label: Label | null = null;
  top: Style | null = null;
  left: Style | null = null;
  bottom: Style | null = null;
  right: Style | null = null;
}

/** A table of PowerPoint. */
export class TableElement {
  readonly type = "table";
  id: string | null = null;
  link: string | null = null;
  description: string | null = null;
  x = 0;
  y = 0;
  columns: number[] = []; // Widths
  rows: number[] = []; // Heights
  cells: TableCell[] = [];
  shadow: Shadow | null = null;
}

/** Where a connector jumps over others. */
export class LineJumps {
  kind = ""; // "arc", "sharp" or "line". Anything else is a gap
  size = 0; // From the middle of a jump to its ends
  points: Point[] = []; // In the order of the path
}

/** A line between two shapes or points. */
export class ConnectorElement {
  readonly type = "connector";
  id: string | null = null;
  link: string | null = null;
  description: string | null = null;
  points: Point[] = [];
  curved = false;
  bezier = false; // Two of three points are the control points of a curve
  corner_radius = 0;
  source_id: string | null = null;
  target_id: string | null = null;
  start_arrow: Arrow | null = null;
  end_arrow: Arrow | null = null;
  jumps: LineJumps | null = null;
  style = new Style();
}

/** Text without a shape, such as the label of a connector. */
export class TextElement {
  readonly type = "text";
  id: string | null = null;
  link: string | null = null;
  description: string | null = null;
  x = 0;
  y = 0;
  label = new Label();
  rotation = 0; // degrees, clockwise, around the position of the element
}

/** Elements that move together, such as a container and its contents. */
export class GroupElement {
  readonly type = "group";
  id: string | null = null;
  link: string | null = null;
  description: string | null = null;
  elements: Element[] = [];
}

export type Element = ShapeElement | ConnectorElement | TextElement | GroupElement | TableElement;

/** One page. Later elements are in front of earlier ones. */
export class Page {
  id: string | null = null; // For links to the page
  name: string | null = null;
  width: number | null = null; // null if the page has no size of its own
  height: number | null = null;
  background: string | null = null;
  elements: Element[] = [];
}

/** Create a part of the model. What is not given has its default. */
export function create<T extends object>(type: new () => T, values: Partial<T>): T {
  return Object.assign(new type(), values);
}
