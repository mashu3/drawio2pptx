/** Reads the style of draw.io cells, such as "ellipse;fillColor=#FF0000;". */
import { FILL_PATTERNS } from "../data/lines";
import { lookup } from "../data/lookup";
import { EDGE_DEFAULTS, NAMED_STYLES, SHAPE_NAMES, WITHOUT_DEFAULTS, type StyleValues } from "../data/shapes";
import { attribute, findAll, parseHtml } from "../dom";
import { create, Shadow, Style } from "../model/model";
import { parseNumber } from "../numbers";
import { parseAlpha, parseColor } from "./color";

/** Finds a color in the style attribute of HTML elements. */
const CSS_COLOR = /(?<![\w-])color:\s*([^;]+)/;

/** Return all key=value entries of a style. The last one counts if a key is repeated. */
export function parseStyle(style: string): StyleValues {
  const values = Object.create(null) as StyleValues; // without inherited names such as "constructor"
  for (const part of style.split(";")) {
    const index = part.indexOf("=");
    if (index >= 0) values[part.slice(0, index).trim()] = part.slice(index + 1).trim();
  }
  return values;
}

export function cssColor(css: string): string | null {
  return parseColor(CSS_COLOR.exec(css)?.[1]);
}

/**
 * Replace the named styles in a style (text, image, label) by what they stand for, and add the defaults of
 * connectors. Names count at any place: what comes later replaces what comes earlier.
 */
export function expandNamedStyle(style: string, isEdge = false): string {
  const values = parseStyle("");
  Object.assign(values, style.startsWith(";") ? WITHOUT_DEFAULTS : isEdge ? EDGE_DEFAULTS : {});
  for (const part of style.split(";")) {
    Object.assign(values, part.includes("=") ? parseStyle(part) : lookup(NAMED_STYLES, part));
  }
  return Object.entries(values).map(([key, value]) => `${key}=${value}`).join(";");
}

interface ColorReference {
  ofParent: boolean;
  key?: string;
  /** What applies without that color. */
  fallback?: string;
}

/** Colors that stand for another one. Without a key, it is the one with the same key. */
const COLOR_REFERENCES: Record<string, ColorReference> = {
  inherit: { ofParent: true },
  parentFillColor: { ofParent: true, key: "fillColor" },
  parentStrokeColor: { ofParent: true, key: "strokeColor" },
  fillColor: { ofParent: false, key: "fillColor", fallback: "#ffffff" },
  strokeColor: { ofParent: false, key: "strokeColor", fallback: "#000000" },
};

/** Replace colors that stand for another one of the same cell or its parent. Without one, the default applies. */
export function resolveColorReferences(cells: Element[]): void {
  const byId = new Map(cells.map((cell) => [cell.getAttribute("id"), cell]));
  const find = (cell: Element | undefined, key: string, depth = 0): string | undefined => {
    const value = cell && parseStyle(attribute(cell, "style"))[key];
    const reference = lookup(COLOR_REFERENCES, value ?? "");
    if (!cell || !reference) return value;
    if (value === key || depth > cells.length) return undefined;
    const owner = reference.ofParent ? byId.get(cell.getAttribute("parent")) : cell;
    const color = find(owner, reference.key ?? key, depth + 1);
    return reference.fallback && (color === undefined || color === "default") ? reference.fallback : color;
  };
  const isReference = (part: string): boolean =>
    part.includes("=") && lookup(COLOR_REFERENCES, part.slice(part.indexOf("=") + 1)) !== undefined;
  for (const cell of [...cells].reverse()) { // Those inside of others come last
    const parts = attribute(cell, "style").split(";");
    if (!parts.some(isReference)) continue;
    cell.setAttribute("style", parts.flatMap((part) => {
      if (!isReference(part)) return [part];
      const key = part.slice(0, part.indexOf("="));
      const color = find(cell, key.trim());
      return color === undefined ? [] : [`${key}=${color}`];
    }).join(";"));
  }
}

/** Return a color as RRGGBB, or null if there is none. "default" stands for the given color. */
function readColor(value: string | null, fallback: string | null = null): string | null {
  const low = (value ?? "").trim().toLowerCase();
  return low === "default" || low === "auto" ? fallback : parseColor(value);
}

/** Reads a cell. Attributes of the cell have priority over its style. */
/** Whether a shape is sketched with a pencil, which hatches its fill. The other style only bends its lines. */
export function isRough(style: StyleValues): boolean {
  return style.sketch === "1" && style.sketchStyle !== "comic";
}

const DIRECTIONS = ["east", "south", "west", "north"]; // Clockwise

export class CellStyle {
  readonly text: string;
  readonly values: StyleValues;

  constructor(private readonly cell: Element) {
    this.text = attribute(cell, "style");
    this.values = parseStyle(this.text);
  }

  private get(key: string): string | null {
    return this.cell.getAttribute(key) ?? this.values[key] ?? null;
  }

  number(key: string, fallback: number): number {
    return parseNumber(this.values[key]) ?? fallback;
  }

  /** The fill. Shapes are white if their style has none, and black if it is empty. */
  get fill(): string | null {
    const raw = this.get("fillColor");
    if (raw?.trim() === "") return "000000";
    const color = readColor(raw, "FFFFFF");
    if (color || (raw ?? "").trim().toLowerCase() === "none") return color;
    if (attribute(this.cell, "vertex") !== "1") return null;
    return "FFFFFF";
  }

  get gradientColor(): string | null {
    return readColor(this.get("gradientColor"), "E0E0E0");
  }

  /** north, south, east, west or radial. It turns with the direction of a shape. */
  private get gradientDirection(): string | null {
    const name = this.values.gradientDirection || null;
    const turn = DIRECTIONS.indexOf(this.values.direction ?? "");
    const start = (name ?? "").toLowerCase();
    if (attribute(this.cell, "vertex") !== "1" || turn < 0 || this.gradientColor === null || start === "radial") {
      return name;
    }
    return DIRECTIONS[(DIRECTIONS.indexOf(DIRECTIONS.includes(start) ? start : "south") + turn) % 4];
  }

  /** The color below the header of a swimlane. It has none by default. */
  get swimlaneFill(): string | null {
    return readColor(this.values.swimlaneFillColor ?? null, "FFFFFF");
  }

  /** The line, which is black by default. */
  get stroke(): string | null {
    const raw = this.get("strokeColor");
    return raw?.trim().toLowerCase() === "none" ? null : readColor(raw) ?? "000000";
  }

  /** The color of the text, which can also be set within an HTML label. */
  get fontColor(): string | null {
    const color = parseColor(this.get("fontColor"));
    const value = attribute(this.cell, "value");
    if (color || !value.includes("<font") || this.get("html") !== "1") return color;
    for (const font of findAll(parseHtml(value), "font")) {
      const inner = cssColor(attribute(font, "style"));
      if (inner) return inner;
    }
    return null;
  }

  get labelBackground(): string | null {
    return readColor(this.get("labelBackgroundColor"), "FFFFFF");
  }

  /** The shadow set on the cell or on the whole page, or null. */
  private getShadow(page: Element): Shadow | null {
    return (this.get("shadow") ?? "").trim() === "1" || page.getAttribute("shadow") === "1" ? this.shadow : null;
  }

  /** The look of the shadow that a shape or its text has if it is switched on. */
  get shadow(): Shadow {
    const { color, dx, dy, blur } = new Shadow();
    return create(Shadow, {
      color: parseColor(this.values.shadowColor) ?? color,
      dx: this.number("shadowOffsetX", dx), dy: this.number("shadowOffsetY", dy),
      blur: Math.max(this.number("shadowBlur", blur), 0),
      opacity: Math.min(Math.max(this.number("shadowOpacity", 25) / 100, 0), 1),
    });
  }

  /**
   * The dashes and gaps in line widths. draw.io uses px if fixDash is on.
   *
   * The list is empty for the usual dashes, and null stands for a solid line: draw.io ignores a single number.
   */
  private getDashPattern(strokeWidth: number): number[] | null {
    if (!this.values.dashPattern) return [];
    const texts = this.values.dashPattern.split(/\s+/).filter(Boolean);
    const pattern = texts.map(parseNumber).filter((value) => value !== null);
    if (texts.length < 2 || !pattern.every((value) => value >= 0) || !pattern.some(Boolean)) return null;
    const scale = this.values.fixDash === "1" && strokeWidth > 0 ? 1 / strokeWidth : 1;
    return (pattern.length % 2 ? [...pattern, ...pattern] : pattern).map((value) => value * scale);
  }

  /** The hatching, which is the default of sketched shapes, or null for a plain fill. */
  getFillPattern(fill: string | null): string | null {
    const name = this.values.fillStyle || "auto";
    const sketched = isRough(this.values);
    if (!sketched && name === "hachure") return null; // draw.io only has it for sketched shapes
    if (name === "auto") return sketched && fill !== null && fill !== "FFFFFF" ? "hachure" : null;
    return lookup(FILL_PATTERNS, name) ? name : null;
  }

  /** How a shape or connector is painted. */
  build(page: Element): Style {
    const strokeWidth = this.number("strokeWidth", 1);
    // The outlines of shapes without a width are invisible in draw.io, but PowerPoint would draw a thin line
    const isInvisible = strokeWidth <= 0 && attribute(this.cell, "vertex") === "1";
    const { dash, fill, opacity } = this;
    const { linecap: cap, linejoin: join } = this.values;
    const pattern = dash ? this.getDashPattern(strokeWidth) : [];
    return create(Style, {
      fill, gradient_color: this.gradientColor, gradient_direction: this.gradientDirection,
      fill_pattern: this.getFillPattern(fill), stroke: isInvisible ? null : this.stroke, stroke_width: strokeWidth,
      dash: pattern && dash, dash_pattern: pattern ?? [],
      line_cap: cap === "round" || cap === "square" ? cap : null,
      line_join: join === "round" || join === "bevel" || join === "miter" ? join : null,
      sketch: this.values.sketch === "1" || this.values.comic === "1",
      fill_opacity: opacity.fill * parseAlpha(this.get("fillColor")),
      stroke_opacity: opacity.stroke * parseAlpha(this.get("strokeColor")),
      shadow: this.getShadow(page),
    });
  }

  /** The type of a shape, with one name for all its spellings. */
  get shapeType(): string {
    const shape = this.values.shape?.toLowerCase();
    if (!shape) return "rectangle";
    if (shape === "process") return "predefinedprocess"; // Not the same as mxgraph.flowchart.process, a plain box
    return lookup(SHAPE_NAMES, shape) ?? shape;
  }

  /** The opacity (0 to 1) of the whole shape, its fill and its stroke. draw.io uses percent. */
  get opacity(): { all: number; fill: number; stroke: number } {
    const [all, fill, stroke] = ["opacity", "fillOpacity", "strokeOpacity"].map((key) =>
      Math.min(Math.max(this.number(key, 100) / 100, 0), 1),
    );
    return { all, fill: all * fill, stroke: all * stroke };
  }

  /** The name of the dash pattern, or null for a solid line. */
  get dash(): string | null {
    return this.values.dashed === "1" ? "dashed" : null;
  }

  /** Whether lines wrap. draw.io does this only for whiteSpace=wrap. */
  get wordWrap(): boolean {
    return (this.values.whiteSpace ?? "").toLowerCase() === "wrap";
  }
}
