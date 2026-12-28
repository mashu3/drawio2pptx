/** Writes the text of labels. */
import type { ConversionConfig } from "../config";
import { lookup } from "../data/lookup";
import { charWidth, DEFAULT_FONT_FAMILY, eastAsianFont } from "../fonts";
import { isBlock } from "../formula/mathml";
import { PT_PER_PX, ptToHundredths, pxToEmu } from "../geom/units";
import { create, TextRun, type Insets, type Label, type TextParagraph } from "../model/model";
import { round } from "../numbers";
import { writeFormula } from "./formulas";
import type { Slide } from "./slide";
import { colorNode, el, fillNode, shadowNode, type XmlNode } from "./xml";

/** PowerPoint cannot open files with larger ones. */
const MAX_FONT_SIZE_PT = 4000;
const MAX_SPACE_PT = 1584; // Between lines
const MAX_LINE_SPACING = 132;
const MAX_INDENT_PX = 5376;
const MAX_LIST_START = 32767;
const MAX_SPACING = 400000; // Hundredths of a point, the most that the file format allows
const DEFAULT_FONT_SIZE = 12;
const ALIGN = { left: "l", center: "ctr", right: "r", justify: "just" };
export const ANCHOR = { top: "t", middle: "ctr", bottom: "b" };

/** Indent (px) of each level of a list. */
const LIST_INDENT = 40;

/** With their font, and half of their width relative to the font size. PowerPoint does not show "▪" of Arial. */
const BULLETS: Record<string, [char: string, font: string, middle: number]> = {
  bullet: ["•", "Arial", 0.175], circle: ["○", "Arial", 0.3], square: ["§", "Wingdings", 0.23],
};
const NUMBERS: Record<string, string> = {
  number: "arabicPeriod", "lower-alpha": "alphaLcPeriod", "upper-alpha": "alphaUcPeriod",
  "lower-roman": "romanLcPeriod", "upper-roman": "romanUcPeriod",
};
const ROMAN: [number, string][] = [
  [1000, "m"], [900, "cm"], [500, "d"], [400, "cd"], [100, "c"], [90, "xc"], [50, "l"], [40, "xl"], [10, "x"],
  [9, "ix"], [5, "v"], [4, "iv"], [1, "i"],
];
export const VERTICAL: Record<string, string> = { "vertical-rl": "eaVert", "vertical-lr": "mongolianVert" };

/** The number of a list item as text. */
function formatNumber(number: number, style: string): string {
  let text = String(number);
  if (style.endsWith("alpha") && number > 0) {
    text = String.fromCharCode(97 + ((number - 1) % 26)).repeat(Math.floor((number - 1) / 26) + 1);
  } else if (style.endsWith("roman")) {
    text = "";
    for (const [value, letters] of ROMAN) {
      text += letters.repeat(Math.floor(number / value));
      number %= value;
    }
  }
  return style.startsWith("upper") ? text.toUpperCase() : text;
}

/** How far (px) a bullet or number is from the text. Browsers put numbers right next to it. */
function getBulletIndent({ runs: [run], bullet_style: style, bullet_number: number }: TextParagraph): number {
  const size = run.font_size || DEFAULT_FONT_SIZE;
  const bullet = lookup(BULLETS, style ?? "");
  if (bullet) return size * (0.46 + bullet[2]) + 6.75;
  let width = 0;
  for (const char of `${formatNumber(number, style ?? "")}. `) width += charWidth(char, run.font_family, run.bold);
  return size * width;
}

/** Links to pages or actions of draw.io (data:…) have no counterpart in PowerPoint. */
export function isWebLink(link: string): boolean {
  return /^(https?:\/\/|mailto:)/i.test(link);
}

export function hasImages(label: Label | null): boolean {
  return label !== null && label.paragraphs.some(({ runs }) => runs.some(({ image }) => image));
}

/** The text of a shape without a label. */
export function emptyText(): XmlNode {
  return el(
    "p:txBody", {}, el("a:bodyPr", { rtlCol: 0, anchor: "ctr" }), el("a:lstStyle"),
    el("a:p", {}, el("a:pPr", { algn: "ctr" })),
  );
}

/** The text of a shape, which keeps some space free besides the insets of the label, or of a text box. */
export function writeLabel(label: Label, slide: Slide, config: ConversionConfig, ownInsets: Insets | null): XmlNode {
  const [tIns, lIns, bIns, rIns] = label.insets.map((inset, index) => pxToEmu(inset - (ownInsets?.[index] ?? 0)));
  // PowerPoint cannot clip text, so make it small enough. It only finds the size itself when the text is edited
  const fontScale = label.scale < 1 ? Math.round(label.scale * 100) * 1000 : null;
  const body = el(
    "a:bodyPr",
    {
      rtlCol: ownInsets ? 0 : null, wrap: label.word_wrap ? "square" : "none", tIns, lIns, bIns, rIns,
      anchor: ANCHOR[label.vertical_align], vert: label.vertical ? "vert270" : lookup(VERTICAL, label.direction) ?? null,
    },
    label.shrink ? el("a:normAutofit", { fontScale }) : null,
  );
  return el("p:txBody", {}, body, el("a:lstStyle"), ...writeParagraphs(label, slide, config));
}

/** The lines of a text. */
export function writeParagraphs(label: Label, slide: Slide, config: ConversionConfig): XmlNode[] {
  const paragraphs: XmlNode[] = [];
  let previous: TextParagraph | null = null;
  let start = 1;
  for (const data of label.paragraphs) {
    // PowerPoint counts on while neighboring items have the same start number
    const follows =
      previous?.bullet_style === data.bullet_style && previous.list_level === data.list_level &&
      previous.bullet_number + 1 === data.bullet_number;
    if (data.list_level && !follows) start = data.bullet_number;
    previous = data;
    // PowerPoint for Mac puts formulas too far to the left if they have a line of their own that is indented
    const isMoved =
      (data.align === "center" || data.align === "right") && !(data.list_level && data.bullet_style) &&
      data.runs.some(({ formula }) => isBlock(formula));
    const margin = getMargin(data);
    const runs = data.runs.map((run) => {
      const node = writeRun(data.rule ? strikeTab(run) : run, label, slide, config);
      // Space on one side moves what is in the center by half of it
      const space = isMoved && data.align === "center" ? margin / (run.font_size || DEFAULT_FONT_SIZE) : 0;
      const relate = (link: string) => (isWebLink(link) ? slide.relate({ link }) : null);
      return run.formula ? writeFormula(node, run.formula, data.align, relate, space) : node;
    });
    // The height of an empty line does not depend on its run
    const isEmpty = !data.rule && !data.runs.some(({ text }) => text);
    const end = isEmpty ? el("a:endParaRPr", { sz: getSize(data.runs[0]) }) : null;
    paragraphs.push(el("a:p", {}, writeFormat(data, isMoved ? 0 : margin, start, label), ...runs, end));
  }
  return paragraphs.length ? paragraphs : [el("a:p")]; // PowerPoint needs one
}

/** A horizontal line is a struck out tab that is as wide as the text area. */
function strikeTab(run: TextRun): TextRun {
  return create(TextRun, { ...run, text: "\t", strike: true, underline: false });
}

/** How far (px) a paragraph is indented. */
function getMargin(data: TextParagraph): number {
  return data.indent + LIST_INDENT * data.list_level;
}

/** The format of a paragraph. Lines of lists are indented and have a bullet or number. */
function writeFormat(data: TextParagraph, margin: number, start: number, label: Label): XmlNode {
  const bullet = data.list_level ? data.bullet_style : null;
  const spacing = (name: string, value: number) =>
    el(name, {}, el("a:spcPts", { val: ptToHundredths(Math.min(value, MAX_SPACE_PT)) }));
  const number = bullet && lookup(NUMBERS, bullet);
  const [char, font] = lookup(BULLETS, bullet ?? "") ?? BULLETS.bullet;
  const bullets = number
    ? [el("a:buFont", { typeface: "+mj-lt" }), el("a:buAutoNum", { type: number, startAt: start === 1 ? null : Math.min(Math.max(start, 1), MAX_LIST_START) })]
    : [el("a:buFont", { typeface: font }), el("a:buChar", { char })];
  const [top, left, bottom, right] = label.insets;
  const isUpright = label.vertical || lookup(VERTICAL, label.direction) !== undefined;
  const width = Math.max(isUpright ? label.h - top - bottom : label.w - left - right, 1);
  return el(
    "a:pPr",
    {
      algn: ALIGN[data.align], marL: pxToEmu(Math.min(Math.max(margin, 0), MAX_INDENT_PX)) || null, indent: bullet && -pxToEmu(getBulletIndent(data)),
      rtl: label.direction === "rtl" ? 1 : null,
    },
    data.line_height
      ? spacing("a:lnSpc", data.line_height * PT_PER_PX)
      : el("a:lnSpc", {}, el("a:spcPct", { val: Math.trunc(Math.min(data.line_spacing, MAX_LINE_SPACING) * 100000) })),
    spacing("a:spcBef", data.space_before_pt),
    spacing("a:spcAft", data.space_after_pt ?? 0), ...(bullet ? bullets : []),
    data.rule ? el("a:tabLst", {}, el("a:tab", { pos: pxToEmu(width), algn: "l" })) : null,
  );
}

/** The size of a text in hundredths of a point. */
function getSize({ font_size: size }: TextRun): number {
  return ptToHundredths(Math.min(Math.max((size || DEFAULT_FONT_SIZE) * PT_PER_PX, 1), MAX_FONT_SIZE_PT));
}

function writeRun(data: TextRun, label: Label, slide: Slide, config: ConversionConfig): XmlNode {
  const family = data.font_family || DEFAULT_FONT_FAMILY;
  const typeface = lookup(config.fontReplacements, family) || family;
  const eastAsian = data.language && eastAsianFont(typeface, data.language);
  const background = data.background || label.background;
  const format = el(
    "a:rPr",
    {
      lang: data.language, altLang: data.language && "en-US",
      sz: getSize(data),
      b: Number(data.bold), i: Number(data.italic),
      u: data.underline ? "sng" : "none", strike: data.strike ? "sngStrike" : null,
      baseline: data.baseline ? data.baseline * 1000 : null,
      spc: data.letter_spacing ? Math.max(-MAX_SPACING, Math.min(MAX_SPACING, round(data.letter_spacing * 75))) : null,
    },
    fillNode(data.font_color || "000000", label.opacity),
    label.shadow ? shadowNode(label.shadow) : null,
    background ? el("a:highlight", {}, colorNode(background, label.opacity)) : null,
    el("a:latin", { typeface }),
    eastAsian ? el("a:ea", { typeface: eastAsian }) : null,
    data.link && isWebLink(data.link) && !data.image
      ? el("a:hlinkClick", { "r:id": slide.relate({ link: data.link }) })
      : null,
  );
  // This is how PowerPoint writes control characters
  const text = data.text.replace(
    /[\x00-\x08\x0b\x0c\x0e-\x1f]/g,
    (char) => `_x${char.charCodeAt(0).toString(16).toUpperCase().padStart(4, "0")}_`,
  );
  return el("a:r", {}, format, el("a:t", {}, text));
}
