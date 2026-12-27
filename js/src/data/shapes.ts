/** Facts about the shapes of draw.io: names, defaults, and the PowerPoint shapes that look the same. */
import { parseNumber } from "../numbers";
import { lookup } from "./lookup";

/** The entries of a style, such as fillColor=#FF0000. */
export type StyleValues = Record<string, string | undefined>;

/** Short names for shapes that draw.io can name in more than one way. */
export const SHAPE_NAMES: Record<string, string> = {
  rect: "rectangle",
  rectangle: "rectangle",
  square: "rectangle",
  ellipse: "ellipse",
  circle: "ellipse",
  line: "line", "mxgraph.bpmn.swimlane": "swimlane",
  "mxgraph.basic.pentagon": "pentagon",
  "mxgraph.basic.octagon2": "octagon",
  "mxgraph.basic.acute_triangle": "isosceles_triangle",
  "mxgraph.basic.orthogonal_triangle": "right_triangle",
  "mxgraph.basic.4_point_star_2": "4_point_star",
  "mxgraph.basic.star": "5_point_star",
  "mxgraph.basic.6_point_star": "6_point_star",
  "mxgraph.basic.8_point_star": "8_point_star",
  "mxgraph.basic.smiley": "smiley",
  "mxgraph.flowchart.decision": "decision",
  "mxgraph.flowchart.process": "process",
  "mxgraph.arrows2.arrow": "right_arrow",
};

/** PowerPoint shapes (names of DrawingML) for the shapes of draw.io. */
const PRESETS: Record<string, string> = {
  ellipse: "ellipse",
  circle: "ellipse",
  rect: "rect",
  rectangle: "rect",
  square: "rect",
  line: "line", "mxgraph.bpmn.swimlane": "swimlane",
  rhombus: "diamond",
  parallelogram: "parallelogram",
  trapezoid: "trapezoid",
  step: "chevron",
  cylinder3: "can",
  cylinder: "can",
  process: "roundRect",
  decision: "flowChartDecision",
  hexagon: "hexagon",
  pentagon: "pentagon",
  octagon: "octagon",
  isosceles_triangle: "triangle",
  right_triangle: "rtTriangle",
  "4_point_star": "star4",
  "5_point_star": "star5",
  right_arrow: "rightArrow",
};

/** Shapes without a PowerPoint counterpart that do look like a rectangle. */
export const RECTANGULAR_SHAPES = new Set([
  "", "group", "icon", "image", "label", "swimlane", "table", "tablerow", "text",
]);

const NO_COLORS = { fillColor: "none", strokeColor: "none", gradientColor: "none" };

/** What the named styles of draw.io mean, e.g. in "text;html=1", unless something after them says otherwise. */
export const NAMED_STYLES: Record<string, Record<string, string>> = {
  ellipse: { shape: "ellipse", perimeter: "ellipsePerimeter" },
  rhombus: { shape: "rhombus", perimeter: "rhombusPerimeter" },
  triangle: { shape: "triangle", perimeter: "trianglePerimeter" },
  text: {...NO_COLORS, "align": "left", "verticalAlign": "top"},
  image: {"shape": "image", "verticalAlign": "top", "verticalLabelPosition": "bottom", "labelBackgroundColor": "default"},
  label: {"align": "left", "verticalAlign": "middle", "spacingLeft": "52", "fontStyle": "1", "imageWidth": "42", "imageHeight": "42", "rounded": "1"},
  edgeLabel: {...NO_COLORS, "align": "left", "verticalAlign": "top", "fontSize": "11", "labelBackgroundColor": "default"},
  swimlane: { shape: "swimlane", fontStyle: "1" },
  group: { ...NO_COLORS, verticalAlign: "top" },
  line: { shape: "line", strokeWidth: "4", verticalAlign: "top", spacingTop: "8", labelBackgroundColor: "default" },
  arrow: { shape: "arrow", edgeStyle: "none" },
  fancy: { shadow: "1", glass: "1" },
};
NAMED_STYLES.icon = {
  ...NAMED_STYLES.label, align: "center", imageAlign: "center", verticalLabelPosition: "bottom",
  verticalAlign: "top", spacing: "0", spacingLeft: "0", spacingTop: "6", fontStyle: "0",
  imageWidth: "48", imageHeight: "48", labelBackgroundColor: "default",
};
NAMED_STYLES.roundImage = { ...NAMED_STYLES.image, perimeter: "ellipsePerimeter" };
NAMED_STYLES.rhombusImage = { ...NAMED_STYLES.image, perimeter: "rhombusPerimeter" };
// Each name of a color stands for a gradient, fill and line, and a glass effect and shadow unless it starts with "plain-"
for (const [name, gradientColor, fillColor, strokeColor] of [
  ["gray", "#B3B3B3", "#F5F5F5", "#666666"],
  ["blue", "#7EA6E0", "#DAE8FC", "#6C8EBF"],
  ["green", "#97D077", "#D5E8D4", "#82B366"],
  ["turquoise", "#67AB9F", "#D5E8D4", "#6A9153"],
  ["yellow", "#FFD966", "#FFF2CC", "#D6B656"],
  ["orange", "#FFA500", "#FFCD28", "#D79B00"],
  ["red", "#EA6B66", "#F8CECC", "#B85450"],
  ["pink", "#B5739D", "#E6D0DE", "#996185"],
  ["purple", "#8C6C9C", "#E1D5E7", "#9673A6"],
] as const) {
  const colors = { gradientColor, fillColor, strokeColor };
  NAMED_STYLES[`plain-${name}`] = colors;
  NAMED_STYLES[name] = { ...NAMED_STYLES.fancy, ...colors };
}

/** What the style of a connector has if it does not say something else. */
export const EDGE_DEFAULTS: Record<string, string> = {"fontSize": "11", "labelBackgroundColor": "default"};

/** A style that starts with ";" does without any defaults. */
export const WITHOUT_DEFAULTS: Record<string, string> = { fillColor: "none", strokeColor: "none", endArrow: "none" };

/** Sizes (px, or a fraction of the height for documents) that draw.io uses if the style has none. */
const SIZES: Record<string, Record<string, number>> = {
  swimlane: {"startSize": 23.0},
  table: {"startSize": 40.0},
  tablerow: {"startSize": 40.0},
  umllifeline: {"size": 40.0},
  callout: {"size": 30.0, "position": 0.5, "position2": 0.5, "base": 20.0},
  cylinder3: {"size": 15.0},
  document: {"size": 0.3},
};

/**
 * How far the slanted sides reach into a shape: the default and the largest value, as fractions of its width.
 */
const SLANTS: Record<string, [usual: number, most: number]> = {
  parallelogram: [0.2, 1], trapezoid: [0.2, 0.5], hexagon: [0.25, 0.5], step: [0.2, 1],
};
const FIXED_SLANT = 20; // Default (px) if the style has fixedSize=1

/** Return the PowerPoint shape for a draw.io shape type, or null if there is none. */
export function findPreset(shapeType: string): string | null {
  return lookup(PRESETS, shapeType.toLowerCase()) ?? null;
}

/** Return a number of a style, or the default if it is missing or broken. */
export function styleNumber(style: StyleValues, key: string, fallback: number): number {
  return parseNumber(style[key]) ?? fallback;
}

/** Return a size of a shape: the one in its style or the default of draw.io. */
export function shapeSize(shapeType: string, style: StyleValues, key: string): number {
  return styleNumber(style, key, SIZES[shapeType][key]);
}

/** How far (px) the slanted sides of a shape reach into it, or null if it has none. */
export function slantSize(shapeType: string, style: StyleValues, w: number): number | null {
  const slant = lookup(SLANTS, shapeType);
  if (!slant) return null;
  const [usual, most] = slant;
  if ((style.fixedSize ?? "0") !== "0") return Math.max(0, Math.min(w * most, styleNumber(style, "size", FIXED_SLANT)));
  return w * Math.max(0, Math.min(most, styleNumber(style, "size", usual)));
}

/** Radius (px) of the corners of a rounded rectangle. */
export function cornerRadius(style: StyleValues, w: number, h: number): number {
  const radius = style.absoluteArcSize === "1"
    ? styleNumber(style, "arcSize", 20) / 2
    : (Math.min(w, h) * styleNumber(style, "arcSize", 15)) / 100;
  return Math.max(0, Math.min(radius, w / 2, h / 2));
}

/** The size of a title that swimlaneCorners=1 goes by if it is smaller. */
const LEAST_ROUND_TITLE = 20;

/** Radius (px) of the corners of a rounded swimlane, which depends on the size of its title. */
export function swimlaneRadius(style: StyleValues, w: number, h: number, titleSize: number): number {
  const length = style.horizontal === "0" ? w : h;
  const title = Math.min(titleSize, length);
  const hasCorners = style.swimlaneCorners === "1";
  const size = hasCorners ? Math.max(title, Math.min(LEAST_ROUND_TITLE, w / 3, h / 3)) : title;
  const radius = style.absoluteArcSize === "1"
    ? Math.min(styleNumber(style, "arcSize", 20) / 2, w / 2, h / 2)
    : (size * styleNumber(style, "arcSize", 15)) / 100 * 3;
  return Math.max(0, Math.min(radius, length - title, hasCorners ? length / 2 : title));
}
