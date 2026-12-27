/**
 * Draws shapes with the scripts of draw.io.
 *
 * draw.io draws the shapes of some libraries in code. The scripts are downloaded like the stencils, and script.ts
 * runs them with what they need of draw.io: a canvas, the style of the shape and a few helper functions.
 */
import { lookup } from "../data/lookup";
import { cornerRadius, type StyleValues } from "../data/shapes";
import { textWidth } from "../fonts";
import { parseColor } from "../loader/color";
import type { Point } from "../geom/polyline";
import { create, Gradient, SHAPE_FILL, SHAPE_STROKE } from "../model/model";
import { basicShape, isDrawn } from "./basic";
import { Canvas, merge, type Bounds, type Color, type PaintState } from "./canvas";
import { includeStencil, swapSides, type Drawing } from "./drawing";
import {
  call, construct, getMember, isTrue, Machine, native, ScriptError, ScriptFunction, ScriptObject, toNumber, toText,
  type Value,
} from "./script";

/** Where draw.io keeps the scripts of its shape libraries. */
const FILES: Record<string, string> = {
  "mxgraph.android": "mxAndroid", "mxgraph.aws3d": "mxAWS3D", "mxgraph.bootstrap": "mxBootstrap",
  "mxgraph.cisco_safe": "mxCiscoSafe", "mxgraph.electrical": "mxElectrical", "mxgraph.er": "er/mxER",
  "mxgraph.floorplan": "mxFloorplan", "mxgraph.gmdl": "mxGmdl", "mxgraph.ios": "mockup/mxMockupiOS",
  "mxgraph.ios7ui": "ios7/mxIOS7Ui", "mxgraph.lean_mapping": "mxLeanMap",
  "mxgraph.mockup.buttons": "mockup/mxMockupButtons", "mxgraph.mockup.containers": "mockup/mxMockupContainers",
  "mxgraph.mockup.forms": "mockup/mxMockupForms", "mxgraph.mockup.graphics": "mockup/mxMockupGraphics",
  "mxgraph.mockup.markup": "mockup/mxMockupMarkup", "mxgraph.mockup.misc": "mockup/mxMockupMisc",
  "mxgraph.mockup.navigation": "mockup/mxMockupNavigation", "mxgraph.mockup.text": "mockup/mxMockupText",
  "mxgraph.pid2inst": "pid2/mxPidInstruments", "mxgraph.pid2misc": "pid2/mxPidMisc",
  "mxgraph.pid2valves": "pid2/mxPidValves", "mxgraph.rackgeneral": "rack/mxRack", "mxgraph.sysml": "mxSysML",
};
const STYLE_KEYS = [
  "fillColor", "strokeColor", "fontColor", "fontSize", "fontFamily", "fontStyle", "strokeWidth", "dashed",
  "gradientColor", "opacity", "rounded", "arcSize", "direction", "align", "verticalAlign", "shape", "shadow",
  "startSize", "endSize", "horizontal", "flipH", "flipV", "rotation", "spacing",
];
const DEFAULT_FONT_SIZE = 11;
const CONSTANTS: Record<string, Value> = {
  NONE: "none", ALIGN_LEFT: "left", ALIGN_CENTER: "center", ALIGN_RIGHT: "right", ALIGN_TOP: "top",
  ALIGN_MIDDLE: "middle", ALIGN_BOTTOM: "bottom", DIRECTION_NORTH: "north", DIRECTION_SOUTH: "south",
  DIRECTION_EAST: "east", DIRECTION_WEST: "west", DEFAULT_FONTSIZE: DEFAULT_FONT_SIZE, DEFAULT_FONTFAMILY: "Helvetica",
  FONT_BOLD: 1, FONT_ITALIC: 2, FONT_UNDERLINE: 4, FONT_STRIKETHROUGH: 8, LINE_HEIGHT: 1.2,
  RECTANGLE_ROUNDING_FACTOR: 0.15, LINE_ARCSIZE: 20,
  ...Object.fromEntries(STYLE_KEYS.map((key) => [`STYLE_${key.toUpperCase()}`, key])),
  STYLE_TEXTCOLOR: "textColor", STYLE_VERTICAL_ALIGN: "verticalAlign",
};
const COLORS = /(?:rgba?|hsla?)\([^)]+\)|#[\da-f]{3,8}|[a-z-]+/gi;

/** The script that may contain a shape, without its extension. */
export function findScript(shapeType: string): string | undefined {
  const parts = shapeType.split(".");
  return lookup(FILES, parts.slice(0, 2).join(".")) ?? lookup(FILES, parts.slice(0, 3).join("."));
}

/** draw.io reads numbers in styles as numbers. */
function readStyleValue(value: string): Value {
  const number = value.trim() && !value.toLowerCase().includes("0x") ? Number(value) : NaN;
  return Number.isFinite(number) ? number : value;
}

function readStyle(style: StyleValues): [string, Value][] {
  return Object.entries(style).flatMap(([key, value]) => (value === undefined ? [] : [[key, readStyleValue(value)]]));
}

function getValue(style: Value = null, key: Value = null, fallback: Value = null): Value {
  return (style === null ? null : getMember(style, key)) ?? fallback;
}

function measure(text: Value = "", size: Value = null): ScriptObject {
  const fontSize = size === null ? DEFAULT_FONT_SIZE : toNumber(size);
  const lines = toText(text).split("\n");
  return new ScriptObject({
    x: 0, y: 0, width: Math.max(...lines.map((line) => textWidth(line, fontSize))),
    height: fontSize * 1.2 * lines.length,
  });
}

function extend(callee: Value = null, parent: Value = null): void {
  const prototype = getMember(parent, "prototype");
  if (!(callee instanceof ScriptFunction) || !(prototype instanceof ScriptObject)) throw new ScriptError("not a class");
  callee.values.set("prototype", new ScriptObject({ constructor: callee }, prototype));
}

function decode(text: Value = null): string {
  try {
    return decodeURIComponent(toText(text));
  } catch {
    return toText(text);
  }
}

function createMath(random: () => number): ScriptObject {
  const names = [
    "sin", "cos", "tan", "asin", "acos", "atan", "atan2", "sqrt", "exp", "log", "ceil", "floor", "abs", "pow", "round",
    "min", "max",
  ] as const;
  const { PI, E, SQRT2, SQRT1_2 } = Math;
  return new ScriptObject({
    ...Object.fromEntries(names.map((name) => [
      name, native((...args) => (Math[name] as (...numbers: number[]) => number)(...args.map(toNumber))),
    ])),
    random: native(random), PI, E, SQRT2, SQRT1_2,
  });
}

function createArray(...args: Value[]): Value[] {
  const [length] = args;
  if (args.length !== 1 || typeof length !== "number") return args;
  if (!(length >= 0 && length <= 10_000)) throw new ScriptError("array too long");
  return new Array<Value>(Math.trunc(length)).fill(null);
}

// ---- the classes that shapes are based on ----
const callMember = (owner: Value, name: string, args: Value[]): Value => call(getMember(owner, name), owner, args);

const paintBox = new ScriptFunction((self, args) => {
  for (const name of ["paintBackground", "paintForeground"]) callMember(self, name, args);
});

/** How shapes are painted that only describe their path. */
const paintWithPath = new ScriptFunction((self, [canvas = null, x = null, y = null, w = null, h = null]) => {
  callMember(canvas, "translate", [x, y]);
  callMember(canvas, "begin", []);
  callMember(self, "redrawPath", [canvas, x, y, w, h]);
  callMember(canvas, "fillAndStroke", []);
});

const getArcSize = new ScriptFunction((self, [w, h]) => {
  const style = getMember(self, "style");
  const values = Object.create(null) as StyleValues;
  if (style instanceof ScriptObject) for (const [key, value] of style.values) values[key] = toText(value);
  return cornerRadius(values, toNumber(w), toNumber(h));
});

const turn = new ScriptFunction((self, [canvas]) => {
  if (canvas instanceof ScriptCanvas) canvas.turn(getMember(self, "direction"));
});

const createClass = (prototype: Record<string, Value> = {}): ScriptFunction => {
  const result = native(() => undefined);
  result.values.set("prototype", new ScriptObject(prototype));
  return result;
};

function createClasses(): Record<string, ScriptFunction> {
  const nothing = native(() => undefined);
  const setFields = (...names: string[]) => new ScriptFunction((self, args) => {
    if (!(self instanceof ScriptObject)) return;
    for (const [index, name] of names.entries()) self.values.set(name, args[index] ?? null);
  });
  const classes: Record<string, ScriptFunction> = {
    mxShape: createClass({
      paintVertexShape: paintBox, paintBackground: nothing, paintForeground: nothing, getArcSize, updateTransform: turn,
      getConstraints: nothing,
    }),
  };
  const names = ["mxActor", "mxCylinder", "mxArrow", "mxArrowConnector", "mxEllipse", "mxRectangleShape", "mxLabel"];
  for (const name of names) {
    classes[name] = createClass();
    extend(classes[name], classes.mxShape);
  }
  (classes.mxActor.values.get("prototype") as ScriptObject).values.set("paintVertexShape", paintWithPath);
  return {
    ...classes, mxPoint: setFields("x", "y"), mxRectangle: setFields("x", "y", "width", "height"),
    mxConnectionConstraint: nothing,
  };
}

/** All shapes by their name: those of scripts, and the others that are drawn without PowerPoint shapes. */
class Shapes extends ScriptObject {
  override get(key: string): Value {
    if (!this.values.has(key) && isDrawn(key.toLowerCase())) {
      const paint = native((canvas, x, y, w, h) => {
        if (!(canvas instanceof ScriptCanvas)) return;
        canvas.drawBasicShape(key.toLowerCase(), toNumber(x), toNumber(y), toNumber(w), toNumber(h));
      });
      this.values.set(key, createClass({ paintVertexShape: paint, updateTransform: turn }));
    }
    return this.values.get(key) ?? null;
  }
}

/** Finds the stencils that a shape uses. */
export type FindIcon = (name: string) => Element | null;

/** The shapes that scripts have defined. */
export class ShapeScripts {
  readonly shapes = new Map<string, ScriptFunction>();
  private readonly shapesByName = new Shapes();
  private readonly stencils = new ScriptObject();
  private readonly machine: Machine;
  private seed = 1;

  constructor() {
    const utils: Record<string, (...args: Value[]) => Value | void> = {
      extend, getValue, getColorValue: getValue, getNumber: (...args) => toNumber(getValue(...args)),
      getSizeForString: measure, safeDecodeURIComponent: decode, htmlEntities: (text) => toText(text),
      trim: (text) => toText(text).trim(), parseColorList: (text) => toText(text).match(COLORS) ?? [],
      clone: (value = null) => (value instanceof ScriptObject ? new ScriptObject(value.values, value.parent) : value),
      forEach: (items = null, callee = null) => {
        for (const [index, item] of (Array.isArray(items) ? items : []).entries()) call(callee, null, [item, index]);
      },
      bind: (self = null, callee = null) => new ScriptFunction((_, args) => call(callee, self, args)),
    };
    const text = native((value = "") => toText(value));
    text.values.set("fromCharCode", native((...codes) => String.fromCharCode(...codes.map(toNumber))));
    this.machine = new Machine({
      ...createClasses(), Math: createMath(() => this.random()), mxConstants: new ScriptObject(CONSTANTS),
      mxUtils: new ScriptObject(Object.fromEntries(Object.entries(utils).map(([name, run]) => [name, native(run)]))),
      mxCellRenderer: new ScriptObject({
        registerShape: native((name, shape) => this.register(name, shape)), defaultShapes: this.shapesByName,
      }),
      mxStencilRegistry: this.stencils, parseFloat: native((value) => parseFloat(toText(value))),
      parseInt: native((value, radix) => parseInt(toText(value), toNumber(radix))),
      isNaN: native((value) => Number.isNaN(value == null ? NaN : toNumber(value))),
      Number: native((value) => toNumber(value)),
      Array: native(createArray), String: text,
    });
  }

  /** The same numbers for every drawing, and in all versions. */
  private random(): number {
    this.seed = (this.seed * 16807) % 2147483647;
    return this.seed / 2147483647;
  }

  private register(name: Value = null, shape: Value = null): void {
    if (typeof name !== "string" || !(shape instanceof ScriptFunction)) return;
    this.shapes.set(name.toLowerCase(), shape);
    this.shapesByName.values.set(name, shape);
  }

  /** Run a script, which registers its shapes. */
  load(text: string): void {
    this.machine.run(text);
  }

  /** Draw a shape. Throws a ScriptError if its script fails. */
  draw(
    name: string, style: StyleValues, w: number, h: number, find: FindIcon, label = "",
    parentStyle: StyleValues | null = null,
  ): Drawing {
    const canvas = new Canvas(style, [0, 0, w, h]);
    const values = new ScriptObject({
      fillColor: "#ffffff", strokeColor: "#000000", fontColor: "#000000", fontSize: 12, fontFamily: "Helvetica",
      align: "center", verticalAlign: "middle",
      ...Object.fromEntries(readStyle(style).filter(([, value]) => value !== "default")),
    });
    this.stencils.values.set("getStencil", native((icon) => wrapStencil(find(toText(icon)))));
    this.machine.start();
    this.seed = 1;
    const parent = parentStyle && new ScriptObject({ style: new ScriptObject(new Map(readStyle(parentStyle))) });
    const view = new ScriptObject({
      getState: native(() => parent),
      graph: new ScriptObject({
        getLabel: native(() => label), model: new ScriptObject({ getParent: native(() => null) }),
      }),
    });
    try {
      const shape = construct(this.shapes.get(name) ?? null, []) as ScriptObject;
      // Without a line width in the style, the one that the script gave to the shape
      const ownWidth = toNumber(shape.get("strokewidth"));
      if (!("strokeWidth" in style) && Number.isFinite(ownWidth) && ownWidth > 0) canvas.state.strokeWidth = ownWidth;
      const fields: Record<string, Value> = {
        style: values, state: new ScriptObject({ style: values, view, cell: new ScriptObject() }),
        fill: values.get("fillColor"), stroke: values.get("strokeColor"), strokewidth: canvas.state.strokeWidth,
        scale: 1, opacity: 100, bounds: new ScriptObject({ x: 0, y: 0, width: w, height: h }),
      };
      for (const [key, value] of Object.entries(fields)) shape.values.set(key, value);
      callMember(shape, "paintVertexShape", [new ScriptCanvas(canvas, style), ...canvas.bounds]);
    } catch (error) {
      throw error instanceof ScriptError ? error : new ScriptError(String(error));
    }
    return { parts: merge(canvas.parts, [0, 0, w, h]), texts: canvas.texts };
  }
}

function wrapStencil(stencil: Element | null): ScriptObject | null {
  return stencil && new ScriptObject({
    drawShape: native((canvas, shape, x, y, w, h) => {
      if (!(canvas instanceof ScriptCanvas)) return;
      const style = shape instanceof ScriptObject ? getMember(shape, "style") : null;
      const direction = style instanceof ScriptObject ? getMember(style, "direction") : null;
      const bounds: Bounds = [toNumber(x), toNumber(y), toNumber(w), toNumber(h)];
      canvas.drawStencil(stencil, ...(direction === "north" || direction === "south" ? swapSides(bounds) : bounds));
    }),
  });
}

function limit(alpha: Value = 1): number {
  const value = toNumber(alpha);
  return Number.isFinite(value) ? Math.max(0, Math.min(1, value)) : 1;
}

/** What parts do not have settings for. */
const IGNORED = [
  "end", "setShadow", "setLineJoin", "setLineCap", "setMiterLimit", "setDashPattern", "setFontBackgroundColor",
  "setFontBorderColor", "setShadowColor", "setShadowAlpha", "setShadowOffset", "setFillStyle", "setLink", "setTitle",
];

/** The canvas that scripts draw on. */
class ScriptCanvas extends ScriptObject {
  /** What is painted is gone. Lines without a new "begin" are not drawn. */
  private hasPath = false;

  constructor(private readonly canvas: Canvas, private readonly style: StyleValues) {
    super();
    for (const name of IGNORED) this.values.set(name, native(() => undefined));
    for (const [name, run] of Object.entries(this.methods())) this.values.set(name, native(run));
  }

  private point(x?: Value, y?: Value): Point {
    const { dx, dy } = this.canvas.state;
    const point: Point = [toNumber(x) + dx, toNumber(y) + dy];
    if (!point.every(Number.isFinite)) throw new ScriptError("not a position");
    return point;
  }

  private size(w?: Value, h?: Value): Point {
    const size: Point = [Math.max(toNumber(w), 0), Math.max(toNumber(h), 0)];
    if (!size.every(Number.isFinite)) throw new ScriptError("not a size");
    return size;
  }

  drawStencil(stencil: Element, x: number, y: number, w: number, h: number): void {
    const { direction } = this.canvas.state;
    if (direction === "north" || direction === "south") { // The size is the one before the turn
      [x, y, w, h] = swapSides([x, y, w, h]);
    }
    includeStencil(this.canvas, stencil, [...this.point(x, y), w, h], new Map(), null, direction);
  }

  /** Draw a shape that is not from a script. */
  drawBasicShape(name: string, x: number, y: number, w: number, h: number): void {
    const { direction } = this.canvas.state;
    const size: Point = direction === "north" || direction === "south" ? [h, w] : [w, h];
    const stencil = basicShape(name, { ...this.style, direction }, ...size);
    if (stencil) this.drawStencil(stencil, x, y, w, h);
  }

  turn(direction: Value): void {
    this.canvas.state.direction = typeof direction === "string" ? direction : "";
  }

  private paint(useFill: boolean, useStroke: boolean): void {
    this.canvas.paint(useFill, useStroke);
    this.hasPath = false;
  }

  /** The color of the shape itself keeps its name, because the loader knows more formats. */
  private color(value: Value | undefined, key: string, symbol: string): Color {
    if (value == null || value === "none") return null;
    if (value === this.style[key] && !(key === "fillColor" && this.style.gradientColor)) return symbol;
    return parseColor(toText(value));
  }

  private methods(): Record<string, (...args: Value[]) => void> {
    const { canvas } = this;
    /** Something that adds to a path. */
    const path = (run: (...args: Value[]) => void) => (...args: Value[]) => {
      if (this.hasPath) run(...args);
    };
    /** Something that replaces the path. */
    const box = (run: (...args: Value[]) => void) => (...args: Value[]) => {
      this.hasPath = false;
      run(...args);
    };
    const setState = (values: Partial<PaintState>) => void Object.assign(canvas.state, values);
    return {
      translate: (x, y) => {
        const [dx, dy] = this.point(x, y);
        setState({ dx, dy });
      },
      begin: () => {
        canvas.begin();
        canvas.move(0, 0);
        this.hasPath = true;
      },
      close: path(() => canvas.close()),
      moveTo: path((x, y) => canvas.move(...this.point(x, y))),
      lineTo: path((x, y) => canvas.line(...this.point(x, y))),
      quadTo: path((x1, y1, x, y) => canvas.quad(...this.point(x1, y1), ...this.point(x, y))),
      curveTo: path((x1, y1, x2, y2, x, y) =>
        canvas.curve(...this.point(x1, y1), ...this.point(x2, y2), ...this.point(x, y))),
      arcTo: path((rx, ry, angle, large, sweep, x, y) =>
        canvas.arc(toNumber(rx), toNumber(ry), toNumber(angle), isTrue(large), isTrue(sweep), ...this.point(x, y))),
      rect: box((x, y, w, h) => canvas.rect(...this.point(x, y), ...this.size(w, h))),
      roundrect: box((x, y, w, h, dx, dy) =>
        canvas.roundRect(...this.point(x, y), ...this.size(w, h), ...this.size(dx, dy))),
      ellipse: box((x, y, w, h) => canvas.ellipse(...this.point(x, y), ...this.size(w, h))),

      fill: () => this.paint(true, false),
      stroke: () => this.paint(false, true),
      fillAndStroke: () => this.paint(true, true),
      text: (x, y, _w, _h, text = "", align = null, valign = null, _wrap, _form, _overflow, _clip, rotation = 0) =>
        canvas.text(
          text === null ? "" : toText(text), ...this.point(x, y), toText(align || "left"), toText(valign || "top"),
          Number.isFinite(toNumber(rotation)) ? toNumber(rotation) : 0,
        ),

      save: () => canvas.save(),
      restore: () => canvas.restore(),
      setFillColor: (value) => setState({ fill: this.color(value, "fillColor", SHAPE_FILL), gradient: null }),
      setStrokeColor: (value) => setState({ stroke: this.color(value, "strokeColor", SHAPE_STROKE) }),
      // Like in draw.io, the gradient covers what is painted with it and not the given rectangle
      setGradient: (from, to, _x, _y, _w, _h, direction, startOpacity, endOpacity) => {
        const [fill, color] = [this.color(from, "fillColor", SHAPE_FILL), parseColor(toText(to))];
        setState({
          fill,
          gradient: fill && color ? create(Gradient, {
            color, direction: ["north", "east", "west"].find((name) => name === direction) ?? "south",
            start_opacity: limit(startOpacity), end_opacity: limit(endOpacity),
          }) : null,
        });
      },
      setStrokeWidth: (value = 1) => {
        const width = toNumber(value);
        setState({ strokeWidth: Number.isFinite(width) ? width : 1 });
      },
      setDashed: (value) => setState({ dashed: isTrue(value) && value !== "0" }),
      setAlpha: (value) => canvas.setAlpha(limit(value)),
      setFillAlpha: (value) => setState({ fillAlpha: limit(value) }),
      setStrokeAlpha: (value) => setState({ strokeAlpha: limit(value) }),
      setFontColor: (value) => setState({ fontColor: parseColor(toText(value)) }),
      setFontSize: (value) => setState({ fontSize: toNumber(value) }),
      setFontStyle: (value) => setState({ fontStyle: Math.trunc(toNumber(value)) || 0 }),
      setFontFamily: (value) => setState({ fontFamily: value ? toText(value).split(",")[0] : null }),
    };
  }
}
