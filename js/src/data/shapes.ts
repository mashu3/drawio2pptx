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
  line: "line",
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
  "mxgraph.flowchart.data": "data",
  "mxgraph.flowchart.document": "document",
  "mxgraph.flowchart.process": "process",
  "mxgraph.flowchart.predefined_process": "predefinedprocess",
  "mxgraph.flowchart.paper_tape": "tape",
  "mxgraph.flowchart.manual_input": "manualinput",
  "mxgraph.flowchart.extract": "extract",
  "mxgraph.flowchart.merge_or_storage": "merge",
  "mxgraph.arrows2.arrow": "right_arrow",
  "mxgraph.arrows2.stylisedarrow": "notched_right_arrow",
  "mxgraph.infographic.shadedcube": "cube",
};

/** Shapes that draw.io can also name without "shape=". */
export const UNPREFIXED_SHAPES = new Set([
  "actor", "cloud", "cylinder", "doubleellipse", "hexagon", "process", "rhombus", "swimlane", "triangle",
]);

/** PowerPoint shapes (names of DrawingML) for the shapes of draw.io. */
const PRESETS: Record<string, string> = {
  ellipse: "ellipse",
  circle: "ellipse",
  rect: "rect",
  rectangle: "rect",
  square: "rect",
  line: "line",
  rhombus: "diamond",
  parallelogram: "parallelogram",
  cloud: "cloud",
  trapezoid: "trapezoid",
  step: "chevron",
  cylinder3: "can",
  cylinder: "can",
  cube: "cube",
  document: "flowChartDocument",
  tape: "flowChartPunchedTape",
  data: "flowChartInputOutput",
  datastorage: "flowChartOnlineStorage",
  data_storage: "flowChartOnlineStorage",
  "data-storage": "flowChartOnlineStorage",
  internalstorage: "flowChartInternalStorage",
  internal_storage: "flowChartInternalStorage",
  "internal-storage": "flowChartInternalStorage",
  process: "flowChartProcess",
  predefinedprocess: "flowChartPredefinedProcess",
  predefined_process: "flowChartPredefinedProcess",
  "predefined-process": "flowChartPredefinedProcess",
  decision: "flowChartDecision",
  manualinput: "flowChartManualInput",
  manual_input: "flowChartManualInput",
  extract: "flowChartExtract",
  merge: "flowChartMerge",
  merge_or_storage: "flowChartMerge",
  offpageconnector: "flowChartOffpageConnector",
  hexagon: "hexagon",
  pentagon: "pentagon",
  octagon: "octagon",
  isosceles_triangle: "triangle",
  right_triangle: "rtTriangle",
  "4_point_star": "star4",
  "5_point_star": "star5",
  "6_point_star": "star6",
  "8_point_star": "star8",
  smiley: "smileyFace",
  right_arrow: "rightArrow",
  notched_right_arrow: "notchedRightArrow",
};

/** Shapes without a PowerPoint counterpart that do look like a rectangle. */
export const RECTANGULAR_SHAPES = new Set([
  "", "group", "icon", "image", "label", "swimlane", "table", "tablerow", "text",
]);

/** What the named styles of draw.io mean, e.g. in "text;html=1", unless the style says otherwise. */
export const NAMED_STYLES: Record<string, Record<string, string>> = {
  text: {"align": "left", "verticalAlign": "top"},
  image: {"shape": "image", "verticalAlign": "top", "verticalLabelPosition": "bottom"},
  label: {"align": "left", "verticalAlign": "middle", "spacingLeft": "52", "fontStyle": "1", "imageWidth": "42", "imageHeight": "42", "rounded": "1"},
};

/** Sizes (px, or a fraction of the height for documents) that draw.io uses if the style has none. */
const SIZES: Record<string, Record<string, number>> = {
  swimlane: {"startSize": 23.0},
  table: {"startSize": 40.0},
  tablerow: {"startSize": 40.0},
  umllifeline: {"size": 40.0},
  umlframe: {"width": 60.0, "height": 30.0},
  note: {"size": 30.0},
  folder: {"tabWidth": 60.0, "tabHeight": 20.0},
  cylinder3: {"size": 15.0},
  document: {"size": 0.3},
};

/** Slant of a parallelogram, as a fraction of its height. */
export const PARALLELOGRAM_SKEW = 0.2;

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
