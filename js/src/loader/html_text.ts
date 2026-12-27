/** Text of labels in HTML: a paragraph for each line, and a run for each format. */
import { lookup } from "../data/lookup";
import { attribute } from "../dom";
import { DEFAULT_FONT_FAMILY } from "../fonts";
import { normalizeImagePath } from "../media/image_utils";
import { create, TextParagraph, TextRun, type BulletStyle } from "../model/model";
import { parseNumber } from "../numbers";
import { parseColor } from "./color";
import { readImage, SPACE } from "./label_images";
import { cssColor } from "./style";

/** Elements that start and end a line, as in a browser. */
export const BLOCK_TAGS = new Set([
  "p", "div", "h1", "h2", "h3", "h4", "h5", "h6", "ul", "ol", "li", "dl", "dt", "dd",
  "table", "tr", "blockquote", "pre", "hr", "center", "address", "article", "aside", "details", "fieldset",
  "figcaption", "figure", "footer", "form", "header", "main", "nav", "section", "summary",
]);

/** What browsers do with the text of some elements. */
const [ITALIC, MONOSPACED] = [{ italic: true }, { font_family: "Courier New" }];
const TAG_FORMATS: Record<string, Partial<TextRun>> = {
  th: { bold: true }, ins: { underline: true }, mark: { background: "FFFF00", font_color: "000000" },
  cite: ITALIC, dfn: ITALIC, var: ITALIC, address: ITALIC,
  code: MONOSPACED, kbd: MONOSPACED, samp: MONOSPACED, tt: MONOSPACED, pre: MONOSPACED,
};

/** Relative to the text around them. */
const TAG_SCALES: Record<string, number> = { small: 1 / 1.2, big: 1.2 };

/** Heading sizes relative to the label font size (HTML defaults). */
const HEADING_SCALE: Record<string, number> = { h1: 2.0, h2: 1.5, h3: 1.17, h4: 1.0, h5: 0.83, h6: 0.67 };

/** Margins above and below blocks in browsers, relative to the font size. */
const MARGINS: Record<string, number> = {
  p: 1, h1: 0.67, h2: 0.83, h3: 1, h4: 1.33, h5: 1.67, h6: 2.33, ul: 1, ol: 1, dl: 1, blockquote: 1, pre: 1,
  figure: 1,
};

/** Position of superscript and subscript in percent of the font size (PowerPoint defaults). */
const BASELINES: Record<string, number> = { sup: 30, sub: -25 };

/** Sizes of <font size="1"> to <font size="7">. */
const FONT_SIZES = [8, 10, 12, 14, 18, 24, 36];

/** Font size of labels without one, line height of draw.io relative to the font size, and indent of some blocks (px). */
const DEFAULT_FONT_SIZE = 12;
const LINE_HEIGHT = 1.2;
const INDENTS: Record<string, number> = { blockquote: 40, figure: 40, dd: 40 };

export const ALIGNMENTS: Record<string, TextParagraph["align"]> = {
  left: "left", start: "left", center: "center", right: "right", end: "right", justify: "justify",
};

const LIST_STYLES: Record<string, BulletStyle | null> = {
  disc: "bullet", circle: "circle", square: "square", none: null, decimal: "number", 1: "number",
  a: "lower-alpha", A: "upper-alpha", i: "lower-roman", I: "upper-roman",
  "lower-alpha": "lower-alpha", "lower-latin": "lower-alpha", "upper-alpha": "upper-alpha",
  "upper-latin": "upper-alpha", "lower-roman": "lower-roman", "upper-roman": "upper-roman",
};

/** Color of a rule in browsers. */
const RULE_COLOR = "808080";

const LENGTH = /^(-?\d*\.?\d+)(px|pt|em|rem|%)?$/;

interface List {
  style: BulletStyle | null;
  number: number;
}

export type Css = Record<string, string | undefined>;

export function parseCss(text: string): Css {
  const entries = text.split(";").filter((part) => part.includes(":")).map((part) => {
    const colon = part.indexOf(":");
    return [part.slice(0, colon).trim().toLowerCase(), part.slice(colon + 1).replaceAll("!important", "").trim()];
  });
  return Object.fromEntries(entries) as Css;
}

/** A CSS length in px, or null if there is none. */
export function parseLength(text: string | undefined, fontSize: number): number | null {
  const match = LENGTH.exec((text ?? "").trim().toLowerCase());
  if (!match || match[2] === "%") return null;
  return Number(match[1]) * (lookup({ pt: 4 / 3, em: fontSize, rem: 16 }, match[2] ?? "") ?? 1);
}

/** The margin at a side, or null if it is not set. */
export function getMargin(css: Css, side: "top" | "right" | "bottom" | "left", fontSize: number): number | null {
  const values = (css.margin ?? "").split(/\s+/).filter(Boolean);
  const index = ["top", "right", "bottom", "left"].indexOf(side);
  // Browsers use the opposite side, or the first one, for what is left out
  const value = values[index] ?? values[index - 2] ?? values[0];
  return parseLength(css[`margin-${side}`], fontSize) ?? parseLength(value, fontSize);
}

/** The margin above or below a block, which some of them have without CSS (px). */
export function getBlockMargin(
  tag: string, css: Css, side: "top" | "right" | "bottom" | "left", fontSize: number,
): number {
  return getMargin(css, side, fontSize) ?? (lookup(MARGINS, tag) ?? 0) * fontSize;
}

/** The CSS line height, relative to the one that draw.io uses. */
export function getLineSpacing(text: string | undefined, fontSize: number): number | null {
  const match = LENGTH.exec((text ?? "").trim().toLowerCase());
  if (!match || Number(match[1]) <= 0) return null;
  let value = Number(match[1]);
  if (match[2] === "%") value /= 100;
  else if (["px", "pt", "rem"].includes(match[2])) value = parseLength(text, fontSize)! / fontSize;
  return value / LINE_HEIGHT;
}

function parseCount(text: string): number | null {
  return /^\d+$/.test(text) ? Number(text) : null;
}

function cssValue(css: string, name: string): string | null {
  return new RegExp(`${name}:\\s*([^;]+)`).exec(css)?.[1].trim() ?? null;
}

/** Convert a CSS font size to px. "em" counts from the size of the parent. Returns null if it is unknown. */
function parseFontSize(text: string, parentSize: number | null): number | null {
  const match = /^(\d+(?:\.\d+)?)\s*(pt|px|em)$/i.exec(text);
  if (!match) return parseNumber(text);
  const size = Number(match[1]);
  switch (match[2].toLowerCase()) {
    case "pt": return size / 0.75;
    case "em": return size * (parentSize ?? 12);
    default: return size;
  }
}

/** Collects the text of an HTML fragment line by line, in document order. */
export class ParagraphBuilder {
  readonly paragraphs: TextParagraph[] = [];
  private runs: TextRun[] = [];
  private readonly lists: List[] = []; // Open <ul> and <ol> elements, outermost first
  private bullet: List | null = null; // Bullet of a list item without text yet

  private block: TextParagraph; // The format of new paragraphs
  private letterCase: string | undefined; // text-transform
  private keepsSpace = false;
  private spaceBefore = 0;

  constructor(private readonly base: TextRun, block = create(TextParagraph, {})) {
    this.block = block;
  }

  private addText(text: string, style: TextRun): void {
    if (!this.keepsSpace) {
      text = text.replace(/[ \t\r\n\f]+/g, " "); // a non-breaking space stays
      if (!this.runs.length || this.runs[this.runs.length - 1].text.endsWith(" ")) text = text.replace(/^ +/, "");
    }
    if (this.letterCase === "uppercase") text = text.toUpperCase();
    else if (this.letterCase === "lowercase") text = text.toLowerCase();
    else if (this.letterCase === "capitalize") {
      text = text.replace(/(^|\s)(\S)/g, (_, space: string, letter: string) => space + letter.toUpperCase());
    }
    if (text) this.runs.push(create(TextRun, { ...style, text }));
  }

  private addImage(element: Element, css: Css, style: TextRun, fontSize: number): void {
    const source = attribute(element, "src").trim();
    if (!source || css.display === "none") return;
    const [width, height] = ["width", "height"].map((name) =>
      parseLength(css[name], fontSize) || parseLength(attribute(element, name), fontSize) || null);
    if (css.display === "block") this.endLine();
    const align = (css["vertical-align"] || attribute(element, "align")).toLowerCase();
    const image = readImage(normalizeImagePath(source), width, height, align, fontSize);
    this.runs.push(create(TextRun, { ...style, text: SPACE, image }));
    if (css.display === "block") this.endLine();
  }

  private endLine(keepEmpty = false): void {
    const last = this.runs[this.runs.length - 1];
    if (last) last.text = last.text.replace(/ +$/, "");
    const runs = this.runs.filter((run) => run.text);
    this.runs = [];
    if (!runs.length && !keepEmpty) return;
    const paragraph = create(TextParagraph, {
      ...this.block,
      runs: runs.length ? runs : [create(TextRun, { ...this.base, text: "" })],
      list_level: this.lists.length,
    });
    if (this.bullet) {
      paragraph.bullet_style = this.bullet.style;
      paragraph.bullet_number = this.bullet.number;
      this.bullet = null;
    }
    this.append(paragraph);
  }

  private append(paragraph: TextParagraph): void {
    // Browsers use only the larger one of two margins that meet
    const margin = this.paragraphs[this.paragraphs.length - 1]?.space_after_pt ?? 0;
    paragraph.space_before_pt = Math.max(this.spaceBefore - margin, 0);
    this.spaceBefore = 0;
    this.paragraphs.push(paragraph);
  }

  /** The format of the paragraphs in a block, which inherits the one around it. */
  private readBlock(element: Element, css: Css, fontSize: number): TextParagraph {
    const tag = element.localName;
    const block = create(TextParagraph, this.block);
    const align = css["text-align"] || attribute(element, "align") || (tag === "center" ? "center" : "");
    block.align = lookup(ALIGNMENTS, align.toLowerCase()) ?? block.align;
    block.line_spacing = getLineSpacing(css["line-height"], fontSize) ?? block.line_spacing;
    if (!["ul", "ol", "li"].includes(tag)) {
      // Except for definitions, there is as much space on the right
      const usual = block.align === "center" && tag !== "dd" ? 0 : lookup(INDENTS, tag) ?? 0;
      const margin = getMargin(css, "left", fontSize) ?? usual;
      block.indent = Math.max(block.indent + margin + (parseLength(css["padding-left"], fontSize) ?? 0), 0);
    }
    return block;
  }

  private startItem(element: Element, css: Css, list: List): void {
    list.number = parseCount(attribute(element, "value")) ?? list.number + 1;
    const style = lookup(LIST_STYLES, css["list-style-type"] || css["list-style"] || "");
    this.bullet = { ...list, style: style === undefined ? list.style : style };
  }

  private startList(element: Element, css: Css): void {
    const isNumbered = element.localName === "ol";
    const fallback = isNumbered ? "number" : (["bullet", "circle", "square"] as const)[Math.min(this.lists.length, 2)];
    const style = lookup(LIST_STYLES, css["list-style-type"] || css["list-style"] || attribute(element, "type"));
    const start = parseCount(attribute(element, "start"));
    this.lists.push({ style: style === undefined ? fallback : style, number: start === null ? 0 : start - 1 });
  }

  /** The format of an element, which inherits the one of its parent, with its CSS and font size (px). */
  readStyle(element: Element, parent: TextRun): [style: TextRun, css: Css, fontSize: number] {
    const tag = element.localName;
    const css = attribute(element, "style");
    parent = create(TextRun, { ...parent, ...lookup(TAG_FORMATS, tag) });
    const ownScale = lookup(TAG_SCALES, tag);
    if (ownScale) parent.font_size = (parent.font_size || this.base.font_size || DEFAULT_FONT_SIZE) * ownScale;
    const style = create(TextRun, parent);
    const inherited = parent.font_family || this.base.font_family || DEFAULT_FONT_FAMILY;
    style.font_family = inherited;
    if (tag === "font") {
      style.font_family = attribute(element, "face") || inherited;
      const size = attribute(element, "size").trim();
      if (/^[+-]?\d+$/.test(size)) style.font_size = FONT_SIZES[Number(size) - 1] ?? 12;
      if (attribute(element, "color")) style.font_color = parseColor(attribute(element, "color"));
    }
    const family = cssValue(css, "font-family");
    if (family !== null) style.font_family = family.replace(/^["']+|["']+$/g, "") || inherited;
    const size = cssValue(css, "font-size");
    if (size !== null) style.font_size = parseFontSize(size, parent.font_size);
    style.font_color = cssColor(css) ?? style.font_color;
    const weight = cssValue(css, "font-weight")?.toLowerCase();
    if (weight !== undefined) style.bold = ["bold", "bolder", "700", "800", "900"].includes(weight);
    const slant = cssValue(css, "font-style")?.toLowerCase();
    if (slant !== undefined) style.italic = slant === "italic" || slant === "oblique";
    const decoration = cssValue(css, "text-decoration")?.toLowerCase();
    if (decoration !== undefined) style.underline = decoration.includes("underline");

    if (tag === "b" || tag === "strong") style.bold = true;
    if (tag === "i" || tag === "em") style.italic = true;
    if (tag === "u") style.underline = true;
    style.strike ||= ["s", "strike", "del"].includes(tag) || css.toLowerCase().replaceAll(" ", "").includes("line-through");
    if (tag === "a") style.link = element.getAttribute("href");
    style.baseline = lookup(BASELINES, tag) ?? parent.baseline;
    const properties = parseCss(css);
    style.background = parseColor(properties["background-color"] || properties.background) ?? parent.background;
    const scale = lookup(HEADING_SCALE, tag);
    if (scale !== undefined) {
      style.bold = true;
      if (!("font-size" in properties)) style.font_size = (this.base.font_size || DEFAULT_FONT_SIZE) * scale;
    }
    const fontSize = style.font_size || this.base.font_size || DEFAULT_FONT_SIZE;
    const spacing = properties["letter-spacing"];
    style.letter_spacing = spacing === "normal" ? 0 : parseLength(spacing, fontSize) ?? parent.letter_spacing;
    return [style, properties, fontSize];
  }

  /** Add the content of an element, which inherits the style of its parent. */
  walk(element: Element, parent: TextRun): void {
    const tag = element.localName;
    const [style, css, fontSize] = this.readStyle(element, parent);
    if (tag === "img") {
      this.addImage(element, css, style, fontSize);
      return;
    }

    const outer = [this.block, this.letterCase, this.keepsSpace] as const;
    this.letterCase = css["text-transform"] ?? this.letterCase;
    const space = (css["white-space"] ?? (tag === "pre" ? "pre" : "")).toLowerCase();
    if (space) this.keepsSpace = ["pre", "pre-wrap", "break-spaces"].includes(space);

    const isList = tag === "ul" || tag === "ol";
    const list = this.lists[this.lists.length - 1];
    // Lists in lists have no margins
    const [above, below] = (["top", "bottom"] as const).map((side) =>
      isList && list ? 0 : getBlockMargin(tag, css, side, fontSize) * 0.75);
    if (BLOCK_TAGS.has(tag)) {
      this.endLine();
      this.block = this.readBlock(element, css, fontSize);
      this.spaceBefore = Math.max(this.spaceBefore, above);
    }
    if (tag === "hr") {
      const run = create(TextRun, { ...this.base, text: "", font_color: RULE_COLOR });
      this.append(create(TextParagraph, { ...this.block, runs: [run], align: "left", rule: true }));
    } else if (isList) this.startList(element, css);
    else if (tag === "li" && list) this.startItem(element, css, list);
    const isCell = tag === "td" || tag === "th";
    const nodes = Array.from(element.childNodes);
    if (tag === "q") this.addText("\u201c", style);
    for (const [index, node] of nodes.entries()) {
      if (node.nodeType === Node.TEXT_NODE) {
        this.addText(node.nodeValue ?? "", style);
      } else if (node instanceof Element && node.localName === "br") {
        // A line break at the end of a table cell has no effect
        const following = nodes.slice(index + 1);
        const isLast = following.every((other) => other.nodeType === Node.TEXT_NODE && !other.nodeValue?.trim());
        if (!isCell || !isLast) this.endLine(true);
      } else if (node instanceof Element) {
        this.walk(node, style);
        if (node.localName === "td" || node.localName === "th") this.addText(" ", style);
      }
    }
    if (tag === "q") this.addText("\u201d", style);
    if (BLOCK_TAGS.has(tag)) {
      this.endLine();
      const last = this.paragraphs[this.paragraphs.length - 1];
      if (below && last) last.space_after_pt = Math.max(last.space_after_pt ?? 0, below);
    }
    if (isList) {
      this.lists.pop();
      this.bullet = null;
    }
    [this.block, this.letterCase, this.keepsSpace] = outer;
  }
}

/**
 * Convert the content of an HTML element to paragraphs, one for each line that a browser would show
 * (before wrapping). What the HTML does not set comes from the given run.
 */
export function htmlToParagraphs(root: Element, base: TextRun, align: TextParagraph["align"]): TextParagraph[] {
  const builder = new ParagraphBuilder(base, create(TextParagraph, { align }));
  builder.walk(root, withoutFlags(base));
  return applyDefaults(builder.paragraphs, base);
}

/** What HTML starts with. Its elements could not switch off the flags of a cell, which are added at the end. */
export function withoutFlags(base: TextRun): TextRun {
  return create(TextRun, { ...base, bold: false, italic: false, underline: false, strike: false });
}

/** Use the format of a cell for what its HTML does not set. */
export function applyDefaults(paragraphs: TextParagraph[], base: TextRun): TextParagraph[] {
  for (const run of paragraphs.flatMap((paragraph) => paragraph.runs)) {
    run.font_family ||= base.font_family;
    run.font_size ??= base.font_size;
    run.font_color ||= base.font_color;
    run.bold ||= base.bold;
    run.italic ||= base.italic;
    run.underline ||= base.underline;
    run.strike ||= base.strike;
  }
  return paragraphs;
}
