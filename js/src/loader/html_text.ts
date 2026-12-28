/** Text of labels in HTML: a paragraph for each line, and a run for each format. */
import { lookup } from "../data/lookup";
import { attribute } from "../dom";
import { DEFAULT_FONT_FAMILY } from "../fonts";
import { normalizeImagePath } from "../media/image_utils";
import { create, TextParagraph, TextRun, type BulletStyle } from "../model/model";
import { parseCount } from "../numbers";
import { cleanText } from "../streams";
import { parseColor } from "./color";
import { readImage, SPACE } from "./label_images";

/** Elements that start and end a line, as in a browser. */
export const BLOCK_TAGS = new Set([
  "p", "div", "h1", "h2", "h3", "h4", "h5", "h6", "ul", "ol", "li", "dl", "dt", "dd",
  "table", "tr", "blockquote", "pre", "hr", "center", "address", "article", "aside", "details", "fieldset",
  "figcaption", "figure", "footer", "form", "header", "main", "nav", "section", "summary",
]);

/** What browsers do with the text of some elements. */
const [BOLD, ITALIC, MONOSPACED] = [{ bold: true }, { italic: true }, { font_family: "Courier New" }];
const TAG_FORMATS: Record<string, Partial<TextRun>> = {
  th: BOLD, b: BOLD, strong: BOLD, i: ITALIC, em: ITALIC, mark: { background: "FFFF00", font_color: "000000" },
  cite: ITALIC, dfn: ITALIC, var: ITALIC, address: ITALIC,
  code: MONOSPACED, kbd: MONOSPACED, samp: MONOSPACED, tt: MONOSPACED, pre: MONOSPACED,
};

/** Lines that also run through the elements in these. */
const [UNDERLINED, STRUCK] = [["u", "ins"], ["s", "strike", "del"]];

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

/** Sizes of <font size="1"> to <font size="7">, and CSS names of sizes (px). */
const FONT_SIZES = [10, 13, 16, 18, 24, 32, 48];
const NAMED_SIZES: Record<string, number> = {
  "xx-small": 9, "x-small": 10, small: 13, medium: 16, large: 18, "x-large": 24, "xx-large": 32, "xxx-large": 48,
};
const RELATIVE_SIZES: Record<string, number> = { smaller: 1 / 1.2, larger: 1.2 };

/** Letters are about twice as wide as spaces. */
const BLANK = "\u00a0\u00a0";

/** Elements that browsers do not show. */
const HIDDEN_TAGS = ["style", "script", "title", "head", "template", "noscript"];

/** Font size of labels without one, line height of draw.io relative to the font size, and indent of some blocks (px). */
const DEFAULT_FONT_SIZE = 12;
const LINE_HEIGHT = 1.2;
/** Of each level of a list, unless it has a padding. */
const LIST_INDENT = 40;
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

/** Of a length (px). */
const MAX_LENGTH = 1e6;
const LENGTH = /^(-?(?:\d+(?:\.\d+)?|\.\d+))(px|pt|em|rem|%)?$/;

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
  const length = Number(match[1]) * (lookup({ pt: 4 / 3, em: fontSize, rem: 16 }, match[2] ?? "") ?? 1);
  return Math.min(Math.max(length, -MAX_LENGTH), MAX_LENGTH);
}

/** The margin or padding at a side, or null if it is not set. */
export function getMargin(
  css: Css, side: "top" | "right" | "bottom" | "left", fontSize: number, name = "margin",
): number | null {
  const values = (css[name] ?? "").split(/\s+/).filter(Boolean);
  const index = ["top", "right", "bottom", "left"].indexOf(side);
  // Browsers use the opposite side, or the first one, for what is left out
  const value = values[index] ?? values[index - 2] ?? values[0];
  return parseLength(css[`${name}-${side}`], fontSize) ?? parseLength(value, fontSize);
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
  let value = Math.min(Number(match[1]), MAX_LENGTH);
  if (match[2] === "%") value /= 100;
  else if (["px", "pt", "rem"].includes(match[2])) value = parseLength(text, fontSize)! / fontSize;
  return value / LINE_HEIGHT;
}

/** Convert a CSS font size to px. The size of the parent is for em, % and some names. Null if it is unknown. */
function parseFontSize(value: string | undefined, parentSize: number): number | null {
  const text = (value ?? "").trim().toLowerCase();
  const scale = lookup(RELATIVE_SIZES, text);
  const known = lookup(NAMED_SIZES, text) ?? (scale && parentSize * scale);
  if (known) return known;
  const match = /^((?:\d+(?:\.\d+)?|\.\d+))\s*(px|pt|em|rem|%)?$/.exec(text);
  if (!match) return null;
  const units = { pt: 4 / 3, em: parentSize, "%": parentSize / 100, rem: 16 };
  return Math.min(Number(match[1]) * (lookup(units, match[2] ?? "") ?? 1), MAX_LENGTH);
}

/** Replace each piece of whitespace by a single space, as browsers do. A non-breaking space stays. */
export function collapseSpace(text: string): string {
  return text.replace(/[ \t\r\n\f]+/g, " ");
}

/** Remove what browsers do not show, and leave space where they do. */
export function dropHidden(root: Element): void {
  for (const element of Array.from(root.querySelectorAll("*"))) {
    const css = parseCss(attribute(element, "style"));
    if (
      HIDDEN_TAGS.includes(element.localName) || css.display === "none" ||
      parseFontSize(css["font-size"], DEFAULT_FONT_SIZE) === 0
    ) {
      element.remove();
    } else if (css.visibility === "hidden") {
      const texts = root.ownerDocument.createTreeWalker(element, NodeFilter.SHOW_TEXT);
      while (texts.nextNode()) texts.currentNode.nodeValue = texts.currentNode.nodeValue!.replace(/\S/gu, BLANK);
    }
  }
  root.normalize();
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
      text = collapseSpace(text);
      if (!this.runs.length || this.runs[this.runs.length - 1].text.endsWith(" ")) text = text.replace(/^ +/, "");
    }
    text = cleanText(text);
    if (this.letterCase === "uppercase") text = text.toUpperCase();
    else if (this.letterCase === "lowercase") text = text.toLowerCase();
    else if (this.letterCase === "capitalize") {
      text = text.replace(/(^|\s)(\S)/g, (_, space: string, letter: string) => space + letter.toUpperCase());
    }
    if (text) this.runs.push(create(TextRun, { ...style, text }));
  }

  private addImage(element: Element, css: Css, style: TextRun, fontSize: number): void {
    const source = attribute(element, "src").trim();
    if (!source) return;
    // Browsers ignore negative sizes
    const [width, height] = ["width", "height"].map((name) =>
      [css[name], attribute(element, name)].map((text) => parseLength(text, fontSize)).find((size) => size && size > 0)
        ?? null);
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
    if (tag === "ul" || tag === "ol") {
      const padding = getMargin(css, "left", fontSize, "padding") ?? LIST_INDENT;
      block.indent += (getMargin(css, "left", fontSize) ?? 0) + padding - LIST_INDENT;
    } else if (tag !== "li") {
      // Except for definitions, there is as much space on the right
      const usual = block.align === "center" && tag !== "dd" ? 0 : lookup(INDENTS, tag) ?? 0;
      const margin = getMargin(css, "left", fontSize) ?? usual;
      const padding = parseLength(css["padding-left"], fontSize) ?? 0;
      block.indent = Math.max(block.indent + margin + padding, -LIST_INDENT * this.lists.length);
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
    const css = parseCss(attribute(element, "style"));
    const style = create(TextRun, { ...parent, ...lookup(TAG_FORMATS, tag) });
    style.font_family ||= this.base.font_family || DEFAULT_FONT_FAMILY;
    const outerSize = parent.font_size || this.base.font_size || DEFAULT_FONT_SIZE;
    const [scale, headingScale] = [lookup(TAG_SCALES, tag), lookup(HEADING_SCALE, tag)];
    if (scale) {
      style.font_size = outerSize * scale;
    } else if (headingScale) {
      style.bold = true;
      style.font_size = (this.base.font_size || DEFAULT_FONT_SIZE) * headingScale;
    } else if (tag === "font") {
      style.font_family = attribute(element, "face") || style.font_family;
      const size = /^\s*([+-]?)(\d+)/.exec(attribute(element, "size"));
      if (size) {
        const number = size[1] ? 3 + Number(size[1] + size[2]) : Number(size[2]);
        style.font_size = FONT_SIZES[Math.min(Math.max(number, 1), 7) - 1];
      }
      if (attribute(element, "color")) style.font_color = parseColor(attribute(element, "color"));
    }
    style.font_family = (css["font-family"] ?? "").replace(/^["']+|["']+$/g, "") || style.font_family;
    style.font_size = parseFontSize(css["font-size"], outerSize) || style.font_size;
    style.font_color = parseColor(css.color) ?? style.font_color;
    const weight = (css["font-weight"] ?? "").toLowerCase();
    if (/^(bold|bolder|normal|lighter|\d{1,9})$/.test(weight)) {
      style.bold = weight.startsWith("bold") || Number(weight) >= 600;
    }
    const slant = (css["font-style"] ?? "").toLowerCase();
    if (/^(italic|normal|oblique.*)$/.test(slant)) style.italic = slant !== "normal";
    const lines = (css["text-decoration"] || css["text-decoration-line"] || "").toLowerCase();
    style.underline = parent.underline || (lines ? lines.includes("underline") : UNDERLINED.includes(tag));
    style.strike = parent.strike || (lines ? lines.includes("line-through") : STRUCK.includes(tag));
    if (tag === "a") style.link = element.getAttribute("href");
    style.baseline = lookup(BASELINES, tag) ?? parent.baseline;
    style.background = parseColor(css["background-color"] || css.background) ?? style.background;
    const fontSize = style.font_size || this.base.font_size || DEFAULT_FONT_SIZE;
    const spacing = css["letter-spacing"];
    style.letter_spacing = spacing === "normal" ? 0 : parseLength(spacing, fontSize) ?? parent.letter_spacing;
    return [style, css, fontSize];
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
