/**
 * Shapes that draw.io draws in code.
 *
 * shapes.json and libraries.json describe them, for this version and the Python version. spec/README.md
 * explains their format. They become stencils, so direction, colors and line width work as for stencils.
 */
import libraries from "../../../drawio2pptx/stencil/libraries.json";
import shapes from "../../../drawio2pptx/stencil/shapes.json";
import { lookup } from "../data/lookup";
import { cornerRadius, styleNumber, type StyleValues } from "../data/shapes";
import { parseXml } from "../dom";
import type { Insets } from "../model/model";
import { BPMN_SHAPES, drawBpmnShape, drawEvent } from "./bpmn";
import { calculate, FUNCTIONS } from "./expression";

interface Definition {
  style?: Record<string, number | string>;
  let?: Record<string, string>;
  draw: string | string[];
  label?: string | string[];
  bounded?: string | string[];
}
type Corner = [x: number, y: number, sharp: boolean];

const DEFINITIONS = { ...shapes, ...libraries } as unknown as Record<string, Definition | string>;

/** Number of values after each command. The points of P and PL go on to the next command. */
const VALUES: Record<string, number> = {
  M: 2, L: 2, Q: 4, C: 6, A: 6, Z: 0, ARC: 6, ARCBACK: 6, R: 4, RR: 5, E: 4,
  P: 0, PL: 0, F: 0, S: 0, FS: 0, USE: 5, ICON: 5, ICON1: 5, SHADE: 1, if: 1, else: 0, end: 0,
  save: 0, restore: 0, dash: 1, width: 1, alpha: 1, fillcolor: 1, strokecolor: 1, gradient: 3,
};
const PAINT: Record<string, string> = { F: "<fill/>", S: "<stroke/>", FS: "<fillstroke/>" };

function find(name: string): Definition | undefined {
  const definition = lookup(DEFINITIONS, name);
  return typeof definition === "string" ? (DEFINITIONS[definition] as Definition) : definition;
}

/** An instruction for a point, or for the control points and the end of a curve. */
function pointTag(command: string, values: number[]): string {
  const [a, b, c, d, e, f] = values;
  if (command === "Q") return `<quad x1="${a}" y1="${b}" x2="${c}" y2="${d}"/>`;
  if (command === "C") return `<curve x1="${a}" y1="${b}" x2="${c}" y2="${d}" x3="${e}" y3="${f}"/>`;
  return `<${command === "M" ? "move" : "line"} x="${a}" y="${b}"/>`;
}

function arcTag(rx: number, ry: number, large: number, sweep: number, x: number, y: number): string {
  return `<arc rx="${rx}" ry="${ry}" x-axis-rotation="0" large-arc-flag="${large}" sweep-flag="${sweep}" x="${x}" y="${y}"/>`;
}

/** Part of an ellipse from one angle to another (0 to 1, clockwise from the top), or the way back. */
function arcPath(back: boolean, dx: number, dy: number, values: number[]): string {
  const [x, y, rx, ry] = values;
  const [start, end] = values.slice(4).map((angle) => Math.max(0, Math.min(1, angle)));
  const sweep = end > start ? (end - start === 1 ? 1 : end - start) : end < start ? end - start + 1 || 1 : 0;
  const angles = [start, start + sweep / 2, start + sweep];
  if (back) angles.reverse();
  const [first, ...others] = angles.map((angle): [number, number] => [
    x + dx + rx * Math.sin(2 * Math.PI * angle), y + dy - ry * Math.cos(2 * Math.PI * angle),
  ]);
  return pointTag(back ? "L" : "M", first) + others.map((point) => arcTag(rx, ry, 0, back ? 0 : 1, ...point)).join("");
}

/** A shape of shapes.json with a certain size and style. */
class Shape {
  private readonly names: Record<string, number>;
  private readonly functions: typeof FUNCTIONS;

  constructor(private readonly definition: Definition, private readonly style: StyleValues, w: number, h: number) {
    const rounded = style.rounded === "1";
    const scale = style.absoluteArcSize === "1" ? 1 : Math.min(w, h);
    const corner = (size: number) => styleNumber(style, "arcSize", size) * scale;
    this.functions = { ...FUNCTIONS, corner };
    this.names = {
      w, h, pi: Math.PI, tan30: Math.tan(Math.PI / 6), strokeWidth: styleNumber(style, "strokeWidth", 1),
      rounded: Number(rounded), radius: rounded ? cornerRadius(style, w, h) : 0,
      arc: styleNumber(style, "arcSize", 20) / 2, corner10: "arcSize" in style ? corner(0) : 10,
    };
    for (const [key, fallback] of Object.entries(definition.style ?? {})) {
      this.names[key] = this.readStyle(key, String(fallback));
    }
    for (const [key, text] of Object.entries(definition.let ?? {})) this.names[key] = this.value(text);
  }

  private value(text: string): number {
    return calculate(text, this.names, this.functions);
  }

  private readStyle(key: string, fallback: string): number {
    // "left": "tabPosition=left" asks whether the style has this value. "|" separates several values
    const question = /^(\w+)([=~])([\w| ]+)$/.exec(fallback);
    if (question?.[2] === "=") return Number(question[3].split("|").includes(this.style[question[1]] ?? ""));
    if (question) { // "right": "dirs~right|x" asks whether it is in a list
      const words = (this.style[question[1]] ?? "").toLowerCase().split(/[,|\s]+/);
      return Number(question[3].split("|").some((word) => words.includes(word)));
    }
    if (fallback.endsWith("=?")) { // Whether the style has any value but "none"
      return Number(!["", "none"].includes(this.style[fallback.slice(0, -2)] ?? ""));
    }
    // "y": "tabHeight|15" gives a value another name and default
    const [other, source = key] = fallback.split("|").reverse();
    const value = styleNumber(this.style, source, Number.NaN);
    return Number.isFinite(value) ? value : this.value(other);
  }

  /** What the label keeps free at the top, left, bottom and right. */
  insets(): Insets {
    const text = this.definition.label ?? (this.style.boundedLbl === "1" ? this.definition.bounded : undefined);
    if (text === undefined) return [0, 0, 0, 0];
    const values = Array.isArray(text) ? text : text.split(" ");
    return values.map((value) => Math.max(this.value(value), 0)) as Insets;
  }

  /** Fill in values of the style, as in "mxgraph.gcp2.{prIcon|default}". Null if there is no value. */
  private iconName(template: string): string | null {
    let complete = true;
    const name = template.replace(/{(.*?)}/g, (_, text: string) => {
      const [key, fallback = ""] = text.split("|");
      const value = this.style[key] || fallback;
      complete &&= value !== "";
      return value;
    });
    return complete ? name : null;
  }

  /** Return the drawing in the format of stencils, moved by dx and dy. */
  draw(dx = 0, dy = 0): string {
    const tokens = [this.definition.draw].flat().join(" ").split(/\s+/).filter(Boolean);
    let drawing = "";
    let path = "";
    // For each block: whether what is around it is drawn, whether it is drawn, and its end
    const blocks: { around: boolean; condition: boolean; end: string }[] = [];
    let visible = true;
    let index = 0;
    while (index < tokens.length) {
      const command = tokens[index++];
      if (!visible && !["if", "else", "end", "SHADE"].includes(command)) continue;
      const texts = tokens.slice(index, index + VALUES[command]);
      index += texts.length;
      const read = (from = 0) => texts.slice(from).map((text) => this.value(text));
      switch (command) {
        case "if":
        case "SHADE": {
          const value: number = visible ? this.value(texts[0]) : 0;
          const isShade = command === "SHADE" && value !== 0;
          blocks.push({ around: visible, condition: value !== 0, end: isShade ? "<restore/>" : "" });
          visible &&= value !== 0;
          if (isShade) {
            const color = value < 0 ? "#FFFFFF" : "#000000";
            drawing += `<save/><fillalpha alpha="${Math.min(Math.abs(value), 1)}"/><fillcolor color="${color}"/>`;
          }
          break;
        }
        case "else": {
          const { around, condition } = blocks.at(-1)!;
          visible = around && !condition;
          break;
        }
        case "end": {
          const block = blocks.pop()!;
          visible = block.around;
          drawing += block.end;
          break;
        }
        case "F":
        case "S":
        case "FS":
          if (path) drawing += `<path>${path}</path>`;
          path = "";
          drawing += PAINT[command];
          break;
        case "save":
        case "restore":
          drawing += `<${command}/>`;
          break;
        case "fillcolor":
        case "strokecolor":
        case "gradient": {
          const [color, fallback] = texts[0].split(":");
          const details = command === "gradient" ? ` direction="${texts[1]}" alpha="${this.value(texts[2])}"` : "";
          drawing += `<${command} color="${color}"${fallback ? ` default="${fallback}"` : ""}${details}/>`;
          break;
        }
        case "dash":
          drawing += `<dashed dashed="${this.value(texts[0]) ? 1 : 0}"/>`;
          break;
        case "width":
          drawing += `<strokewidth width="${this.value(texts[0])}" fixed="1"/>`;
          break;
        case "alpha":
          drawing += `<alpha alpha="${this.value(texts[0])}"/>`;
          break;
        case "ICON":
        case "ICON1": {
          const name = this.iconName(texts[0]);
          const [x, y, w, h] = read(1);
          const icon = name ? find(name.toLowerCase()) : undefined;
          if (icon) {
            drawing += new Shape(icon, this.style, w, h).draw(dx + x, dy + y);
          } else if (name) {
            const line = command === "ICON1" ? ' strokewidth="1"' : "";
            const size = `x="${x + dx}" y="${y + dy}" w="${w}" h="${h}"`;
            drawing += `<include-shape name="${name.replace(/[<&"]/g, "")}" ${size}${line}/>`;
          }
          break;
        }
        case "USE": {
          const [x, y, w, h] = read(1);
          const used = this.style[texts[0]];
          const definition = used ? find(used.toLowerCase()) : find(texts[0]) ?? find("box");
          if (definition) drawing += new Shape(definition, this.style, w, h).draw(dx + x, dy + y);
          break;
        }
        case "P":
        case "PL": {
          const points: Corner[] = [];
          for (; index < tokens.length && !Object.hasOwn(VALUES, tokens[index]); index += 2) {
            const [x, y] = tokens.slice(index, index + 2);
            points.push([this.value(x.replace("!", "")) + dx, this.value(y) + dy, x.startsWith("!")]);
          }
          path += this.outline(points, command === "P");
          break;
        }
        case "R":
        case "RR":
        case "E": {
          const [x, y, w, h, radius = 0] = read();
          if (w > 0 && h > 0) {
            const r = Math.min(radius, w / 2, h / 2);
            const tag = command === "E" ? "ellipse" : r > 0 ? "roundrect" : "rect";
            const size = r > 0 ? ` arcsize="${(r / Math.min(w, h)) * 100}"` : "";
            drawing += `<${tag} x="${x + dx}" y="${y + dy}" w="${w}" h="${h}"${size}/>`;
          } else {
            drawing += "<path/>";
          }
          break;
        }
        case "Z":
          path += "<close/>";
          break;
        case "ARC":
        case "ARCBACK":
          path += arcPath(command === "ARCBACK", dx, dy, read());
          break;
        case "A": {
          const [rx, ry, large, sweep, x, y] = read();
          path += arcTag(rx, ry, large, sweep, x + dx, y + dy);
          break;
        }
        default:
          path += pointTag(command, read().map((value, i) => value + (i % 2 ? dy : dx)));
      }
    }
    return drawing;
  }

  /** A line through points. Its corners are round if the style says so, except for those with "!". */
  private outline(points: Corner[], close: boolean): string {
    const radius = this.names.rounded ? this.names.arc : 0;
    const end = close ? "<close/>" : "";
    if (!radius) return points.map(([x, y], i) => pointTag(i ? "L" : "M", [x, y])).join("") + end;
    const last = points.length - 1;
    let path = "";
    for (const [i, [x, y, sharp]] of points.entries()) {
      if (!close && (i === 0 || i === last)) {
        path += pointTag(i ? "L" : "M", [x, y]);
        continue;
      }
      const ends = [points[i ? i - 1 : last], points[i < last ? i + 1 : 0]].map(([px, py]) => {
        const distance = Math.hypot(x - px, y - py);
        const part = sharp || !distance ? 0 : Math.min(radius, distance / 2) / distance;
        return [x + (px - x) * part, y + (py - y) * part];
      });
      path += pointTag(path ? "L" : "M", ends[0]);
      if (!sharp) path += pointTag("Q", [x, y, ...ends[1]]);
    }
    return path + end;
  }
}

/** The most lines of a pattern. */
const MAX_LINES = 500;

/** A polygon or line whose points, as parts of the size, are in the style. */
function drawPolygon(style: StyleValues, w: number, h: number): string {
  let points: number[][];
  let curves: (number[] | null)[];
  try {
    const place = (x: unknown, y: unknown): number[] => {
      const point = [Number(x) * w, Number(y) * h];
      if (!point.every(Number.isFinite)) throw new Error("not a point");
      return point;
    };
    points = (JSON.parse(style.polyCoords ?? "[]") as number[][]).map(([x, y]) => place(x, y));
    curves = (JSON.parse(style.polyCurves ?? "[]") as (unknown[] | null)[]).map((curve) =>
      curve?.[0] === "Q" ? place(curve[1], curve[2]) : null);
  } catch {
    return "";
  }
  const isOpen = !["0", ""].includes(style.polyline ?? "0");
  let path = "";
  for (const [index, point] of (isOpen ? points : [...points, ...points.slice(0, 1)]).entries()) {
    const curve = index > 0 ? curves[index - 1] : null;
    if (curve) path += pointTag("Q", [...curve, ...point]);
    else if (index < points.length) path += pointTag(index ? "L" : "M", point);
  }
  return `<path>${path}${isOpen ? "" : "<close/>"}</path><fillstroke/>`;
}

/** A rectangle with lines in it. Each of its sides can be left out. */
function drawPatternRect(style: StyleValues, w: number, h: number): string {
  const pattern = style.fillStyle ?? "none";
  const step = styleNumber(style, "step", 5);
  const slanted = step * 1.41;
  const { max, min } = Math;
  let path = "";
  const add = (names: string[], length: number, distance: number, line: (at: number) => number[]) => {
    if (!names.includes(pattern) || distance <= 0) return;
    const count = min(Math.trunc(length / distance) + 1, MAX_LINES);
    for (let index = 0; index < count; index++) {
      const [x1, y1, x2, y2] = line(index * distance);
      path += pointTag("M", [x1, y1]) + pointTag("L", [x2, y2]);
    }
  };
  add(["diag", "diagGrid"], w + h, slanted, (at) => [max(at - h, 0), min(at, h), min(at, w), max(at - w, 0)]);
  add(["diagRev", "diagGrid"], w + h, slanted, (at) => [w - max(at - h, 0), min(at, h), w - min(at, w), max(at - w, 0)]);
  add(["vert", "grid"], w, step, (at) => [at, 0, at, h]);
  add(["hor", "grid"], h, step, (at) => [0, at, w, at]);
  let drawing = `<rect x="0" y="0" w="${w}" h="${h}"/><fill/>`;
  if (path) {
    const color = (style.fillStrokeColor ?? "#cccccc").replace(/[<>&"]/g, "");
    const width = styleNumber(style, "fillStrokeWidth", 1);
    drawing += `<save/><strokecolor color="${color}"/><strokewidth width="${width}" fixed="1"/>` +
      `<path>${path}</path><stroke/><restore/>`;
  }
  let border = pointTag("M", [0, 0]);
  const corners: [string, number, number][] = [["top", w, 0], ["right", w, h], ["bottom", 0, h], ["left", 0, 0]];
  for (const [side, x, y] of corners) border += pointTag((style[side] ?? "1") === "1" ? "L" : "M", [x, y]);
  return `${drawing}<path>${border}</path><stroke/>`;
}

/** A line that goes up and down, in waves if it is rounded. */
function drawZigzag(style: StyleValues, w: number, h: number): string {
  const isRounded = style.rounded === "1";
  const top = styleNumber(style, "strokeWidth", 1) / (isRounded ? 2 : 1);
  const size = Math.max(styleNumber(style, "size", 10), 5);
  const turns = Math.min(Math.max(Math.floor(w / size + 0.5) - 1, 1), MAX_LINES);
  const step = w / (turns + 1);
  const points = [[0, h / 2]];
  for (let index = 0; index <= turns; index++) points.push([step * (index + 0.5), index % 2 ? h - top : top]);
  points.push([w, h / 2]);
  let path = pointTag("M", points[0]);
  for (const [index, [x2, y2]] of points.slice(1).entries()) {
    const [x1, y1] = points[index];
    const [dx, dy] = [(x2 - x1) * 0.4, (y2 - y1) * 0.4];
    // It only slants where it starts and ends
    path += isRounded
      ? pointTag("C", [x1 + dx, y1 + (index ? 0 : dy), x2 - dx, y2 - (index < turns + 1 ? 0 : dy), x2, y2])
      : pointTag("L", [x2, y2]);
  }
  return `<rect x="0" y="0" w="${w}" h="${h}"/><fill/><path>${path}</path><stroke/>`;
}

/** Shapes that depend on their style in too many ways for shapes.json. */
const CODED: Record<string, (style: StyleValues, w: number, h: number) => string> = {
  "mxgraph.basic.polygon": drawPolygon, "mxgraph.basic.patternfillrect": drawPatternRect, zigzag: drawZigzag,
};

/** Whether this shape is known here. */
export function isDrawn(name: string): boolean {
  return BPMN_SHAPES.includes(name) || Object.hasOwn(CODED, name) || find(name) !== undefined;
}

/** Whether "rounded" changes the look of this shape. */
export function hasRoundCorners(name: string): boolean {
  return [find(name)?.draw ?? ""].flat().join(" ").includes("P ");
}

/** Return the drawing of a shape in stencil format, or null if the name is unknown. */
export function basicShape(name: string, style: StyleValues, w: number, h: number): Element | null {
  if (style.direction === "north" || style.direction === "south") [w, h] = [h, w];
  const definition = find(name);
  let drawing: string;
  if (BPMN_SHAPES.includes(name)) drawing = drawBpmnShape(name, style, w, h);
  else if (Object.hasOwn(CODED, name)) drawing = CODED[name](style, w, h);
  else if (definition) drawing = new Shape(definition, style, w, h).draw();
  else return null;
  if (name.startsWith("mxgraph.bpmn.task")) drawing += drawEvent(style, [0, 0, 20, 20]);
  return parseXml(`<shape w="${w}" h="${h}" strokewidth="inherit"><background>${drawing}</background></shape>`);
}

/** What the label of a shape keeps free at the top, left, bottom and right. */
export function labelInsets(name: string, style: StyleValues, w: number, h: number): Insets {
  const definition = find(name);
  if (!definition) return [0, 0, 0, 0];
  const { direction } = style;
  if (direction === "north" || direction === "south") [w, h] = [h, w];
  const [top, left, bottom, right] = new Shape(definition, style, w, h).insets();
  if (direction === "south") return [left, bottom, right, top];
  if (direction === "west") return [bottom, right, top, left];
  if (direction === "north") return [right, top, left, bottom];
  return [top, left, bottom, right];
}
