/**
 * Events and gateways of BPMN, which draw.io draws in code.
 *
 * A shape has up to three layers: the diamond of a gateway, the rings of an event and a symbol.
 */
import { lookup } from "../data/lookup";
import { styleNumber, type StyleValues } from "../data/shapes";
import type { Point } from "../geom/polyline";

export const BPMN_SHAPES = ["mxgraph.bpmn.shape", "mxgraph.bpmn.event", "mxgraph.bpmn.gateway2"];

const NO_SYMBOL = ["general", "standard", "none"];

type Box = [x: number, y: number, w: number, h: number];

function plus(center: number, reach: number, half: number): Point[] {
  const [low, high, start, end] = [center - half, center + half, center - reach, center + reach];
  return [
    [low, start], [high, start], [high, low], [end, low], [end, high], [high, high],
    [high, end], [low, end], [low, high], [start, high], [start, low], [low, low],
  ];
}

/** A plus turned by 45 degrees. Its arms end at the corners of a box. */
function cross(reachX: number, reachY: number, half: number): Point[] {
  const turned = plus(0, 1, half).map(([x, y]) => [(x - y) * Math.sqrt(0.5), (x + y) * Math.sqrt(0.5)]);
  const size = Math.max(...turned.map(([x]) => x));
  return turned.map(([x, y]): Point => [50 + (x / size) * reachX, 50 + (y / size) * reachY]);
}

/** The points of a clock face or star, clockwise from the top. */
function onCircle(index: number, radius: number): Point {
  const angle = (index * Math.PI) / 6;
  return [50 + radius * Math.sin(angle), 50 - radius * Math.cos(angle)];
}

const HOURS = Array.from({ length: 12 }, (_, index) => index);

/** Outlines of the symbols, in percent of the event or gateway. */
const OUTLINES: Record<string, Point[][]> = {
  message: [[[15, 30], [85, 30], [85, 70], [15, 70]]],
  conditional: [[[30, 16], [70, 16], [70, 84], [30, 84]]],
  escalation: [[[19, 72], [50, 15], [81, 72], [50, 44]]],
  link: [[[27, 58], [27, 42], [56, 42], [56, 33], [73, 50], [56, 67], [56, 58]]],
  error: [[[21, 75], [40, 30], [57, 56], [79, 24], [60, 72], [43, 50]]],
  cancel: [cross(28, 28, 0.15)],
  compensation: [[[28, 50], [50, 35], [50, 65]], [[50, 50], [72, 35], [72, 65]]],
  signal: [[[19, 72], [50, 15], [81, 72]]],
  multiple: [[[20, 41], [50, 19], [80, 41], [69, 75], [31, 75]]],
  parallelMultiple: [plus(50, 30, 7)],
  star: [HOURS.map((index) => onCircle(index, index % 2 ? 100 / 3 / Math.sqrt(3) : 100 / 3))],
  exclusiveGw: [cross(38, 50, 0.13)],
  parallelGw: [plus(50, 50, 12)],
  complexGw: [plus(50, 50, 6), cross(40, 40, 0.1)],
};
/** Lines on top of them. */
const LINES: Record<string, Point[][]> = {
  message: [[[15, 30], [50, 50], [85, 30]]],
  conditional: [23, 41, 59, 77].map((y) => [[30, y], [62, y]]),
  timer: [...HOURS.map((index) => [onCircle(index, 34), onCircle(index, 39)]), [[52, 17], [50, 50], [72, 51]]],
};
const RADII: Record<string, number> = { timer: 39, terminate: 45 };
const SIGNS = ["exclusiveGw", "parallelGw", "complexGw"];

export function hasBpmnSymbol(name: string): boolean {
  return NO_SYMBOL.includes(name) || Object.hasOwn(OUTLINES, name) || Object.hasOwn(RADII, name);
}

function ellipse(x: number, y: number, w: number, h: number): string {
  return w > 0 && h > 0 ? `<ellipse x="${x}" y="${y}" w="${w}" h="${h}"/>` : "<path/>";
}

function path(lines: Point[][], [x, y, w, h]: Box, close: boolean): string {
  const drawing = lines.map((line) => {
    const points = line.map(
      ([px, py], index) => `<${index ? "line" : "move"} x="${x + (px * w) / 100}" y="${y + (py * h) / 100}"/>`,
    );
    return points.join("") + (close ? "<close/>" : "");
  });
  return `<path>${drawing.join("")}</path>`;
}

/** The one or two rings of an event. */
function drawRings(kind: string, box: Box, strokeWidth: number): string {
  const [x, y, w, h] = box;
  if (kind === "end") {
    return `<save/><strokewidth width="${3 * strokeWidth}" fixed="1"/>${ellipse(...box)}<fillstroke/><restore/>`;
  }
  let rings = `${ellipse(...box)}<fillstroke/>`;
  if (["catching", "boundInt", "boundNonint"].includes(kind)) {
    rings += `${ellipse(x + 2, y + 2, w - 4, h - 4)}<stroke/>`;
  } else if (kind === "throwing") {
    rings += `${ellipse(x + 0.02 * w + 2, y + 0.02 * h + 2, 0.96 * w - 4, 0.96 * h - 4)}<stroke/>`;
  }
  return ["eventNonint", "boundNonint"].includes(kind) ? `<save/><dashed dashed="1"/>${rings}<restore/>` : rings;
}

/** A symbol. Those of events that throw something are solid. */
function drawSymbol(name: string, box: Box, solid: boolean): string {
  const [x, y, w, h] = box;
  const isSign = SIGNS.includes(name);
  let colors = solid || isSign ? '<fillcolor color="stroke"/><strokecolor color="fill"/>' : "";
  if (name === "star") colors = '<fillcolor color="stroke"/>';
  let drawing: string;
  if (Object.hasOwn(RADII, name)) {
    const radius = RADII[name] / 100;
    drawing = `${ellipse(x + (0.5 - radius) * w, y + (0.5 - radius) * h, 2 * radius * w, 2 * radius * h)}<fillstroke/>`;
  } else {
    const paint = isSign || (solid && name === "error") ? "<fill/>" : "<fillstroke/>";
    drawing = OUTLINES[name].map((outline) => path([outline], box, true) + paint).join("");
  }
  const lines = lookup(LINES, name);
  if (lines) drawing += `${path(lines, box, false)}<stroke/>`;
  return `<save/>${colors}${drawing}<restore/>`;
}

/** The rings and the symbol that the style asks for. */
export function drawEvent(style: StyleValues, box: Box): string {
  let drawing = "";
  const kind = style.outline ?? "none";
  const symbol = style.symbol ?? "general";
  const kinds = ["standard", "eventInt", "eventNonint", "catching", "boundInt", "boundNonint", "throwing", "end"];
  if (kinds.includes(kind)) drawing += drawRings(kind, box, styleNumber(style, "strokeWidth", 1));
  if (!NO_SYMBOL.includes(symbol) && hasBpmnSymbol(symbol)) {
    drawing += drawSymbol(symbol, box, kind === "throwing" || kind === "end");
  }
  return drawing;
}

/** Return the drawing of a shape in stencil format. */
export function drawBpmnShape(name: string, style: StyleValues, w: number, h: number): string {
  const box: Box = [0, 0, w, h];
  const isNew = name === "mxgraph.bpmn.gateway2";
  if (!isNew && (name === "mxgraph.bpmn.event" || style.background !== "gateway")) return drawEvent(style, box);
  const diamond = `${path([[[50, 0], [100, 50], [50, 100], [0, 50]]], box, true)}<fillstroke/>`;
  const middle: Box = [w / 4, h / 4, w / 2, h / 2];
  if (!isNew) return diamond + drawEvent(style, middle);
  const sign = `${style.gwType ?? "event"}Gw`;
  if (SIGNS.includes(sign)) return diamond + drawSymbol(sign, middle, false);
  if ((style.outline ?? "none") === "none") return diamond;
  return diamond + drawEvent(style, [0.2 * w, 0.2 * h, 0.6 * w, 0.6 * h]);
}
