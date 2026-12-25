/** Text of labels in HTML: a paragraph for each line, and a run for each format. */
import { lookup } from "../data/lookup";
import { attribute } from "../dom";
import { DEFAULT_FONT_FAMILY } from "../fonts";
import { create, TextParagraph, TextRun } from "../model/model";
import { parseNumber } from "../numbers";
import { parseColor } from "./color";
import { cssColor } from "./style";

/** Elements that start and end a line, as in a browser. */
const BLOCK_TAGS = new Set([
  "p", "div", "h1", "h2", "h3", "h4", "h5", "h6", "ul", "ol", "li", "dl", "dt", "dd",
  "table", "tr", "blockquote", "pre", "hr",
]);

/** Heading sizes relative to the label font size (HTML defaults). */
const HEADING_SCALE: Record<string, number> = { h1: 2.0, h2: 1.5, h3: 1.17, h4: 1.0, h5: 0.83, h6: 0.67 };

/** Position of superscript and subscript in percent of the font size (PowerPoint defaults). */
const BASELINES: Record<string, number> = { sup: 30, sub: -25 };

/** Sizes of <font size="1"> to <font size="7">. */
const FONT_SIZES = [8, 10, 12, 14, 18, 24, 36];

interface List {
  style: "bullet" | "number";
  number: number;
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
class ParagraphBuilder {
  readonly paragraphs: TextParagraph[] = [];
  private runs: TextRun[] = [];
  private readonly lists: List[] = []; // Open <ul> and <ol> elements, outermost first
  private bullet: List | null = null; // Bullet of a list item without text yet

  constructor(private readonly base: TextRun) {}

  private addText(text: string, style: TextRun): void {
    text = text.replace(/[ \t\r\n\f]+/g, " "); // a non-breaking space stays
    if (!this.runs.length || this.runs[this.runs.length - 1].text.endsWith(" ")) text = text.replace(/^ +/, "");
    if (text) this.runs.push(create(TextRun, { ...style, text }));
  }

  private endLine(keepEmpty = false, spaceAfter: number | null = null): void {
    const last = this.runs[this.runs.length - 1];
    if (last) last.text = last.text.replace(/ +$/, "");
    const runs = this.runs.filter((run) => run.text);
    this.runs = [];
    if (!runs.length && !keepEmpty) return;
    const paragraph = create(TextParagraph, {
      runs: runs.length ? runs : [create(TextRun, { ...this.base, text: "" })],
      space_after_pt: spaceAfter, list_level: this.lists.length,
    });
    if (this.bullet) {
      paragraph.bullet_style = this.bullet.style;
      paragraph.bullet_number = this.bullet.number;
      this.bullet = null;
    }
    this.paragraphs.push(paragraph);
  }

  /** The format of an element, which inherits the one of its parent. */
  private readStyle(element: Element, parent: TextRun): TextRun {
    const tag = element.localName;
    const css = attribute(element, "style");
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
    return style;
  }

  /** Add the content of an element, which inherits the style of its parent. */
  walk(element: Element, parent: TextRun): void {
    const tag = element.localName;
    const style = this.readStyle(element, parent);
    let spaceAfter: number | null = null;
    const scale = lookup(HEADING_SCALE, tag);
    if (scale !== undefined) {
      style.bold = true;
      if (this.base.font_size !== null) {
        style.font_size = this.base.font_size * scale;
        spaceAfter = Math.max(3, style.font_size * 0.6); // Browsers leave a margin below headings
      }
    }

    const isList = tag === "ul" || tag === "ol";
    const list = this.lists[this.lists.length - 1];
    if (BLOCK_TAGS.has(tag)) this.endLine();
    if (isList) {
      this.lists.push({ style: tag === "ol" ? "number" : "bullet", number: 0 });
    } else if (tag === "li" && list) {
      list.number += 1;
      this.bullet = { ...list };
    }
    const isCell = tag === "td" || tag === "th";
    const nodes = Array.from(element.childNodes);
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
    if (BLOCK_TAGS.has(tag)) this.endLine(false, spaceAfter);
    if (isList) {
      this.lists.pop();
      this.bullet = null;
    }
  }
}

/**
 * Convert the content of an HTML element to paragraphs, one for each line that a browser would show
 * (before wrapping). What the HTML does not set comes from the given run.
 */
export function htmlToParagraphs(root: Element, base: TextRun): TextParagraph[] {
  const builder = new ParagraphBuilder(base);
  builder.walk(root, create(TextRun, { ...base, bold: false, italic: false, underline: false, strike: false }));
  for (const run of builder.paragraphs.flatMap((paragraph) => paragraph.runs)) {
    run.font_family ||= base.font_family;
    run.font_size ??= base.font_size;
    run.font_color ||= base.font_color;
    run.bold ||= base.bold;
    run.italic ||= base.italic;
    run.underline ||= base.underline;
    run.strike ||= base.strike;
  }
  return builder.paragraphs;
}
