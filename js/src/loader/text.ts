/** Reads the labels of draw.io cells, which are plain text or HTML. */
import { parseHtml } from "../dom";
import { measure } from "../formula/size";
import { DEFAULT_FONT_FAMILY } from "../fonts";
import { create, Label, TextParagraph, TextRun } from "../model/model";
import { parseNumber } from "../numbers";
import { readFormulas } from "./formulas";
import { layOutHtml } from "./html_tables";
import { applyDefaults, collapseSpace, dropHidden, htmlToParagraphs, withoutFlags } from "./html_text";
import { parseColor } from "./color";
import { placeImages, reserveSpace } from "./label_images";
import { parseStyle, type CellStyle } from "./style";
import type { StyleValues } from "../data/shapes";

/** Estimate the size of a text (px) from its content and font size. */
export function estimateTextSize(paragraphs: TextParagraph[]): [width: number, height: number] {
  if (!paragraphs.length) return [10, 10];
  const allRuns = paragraphs.flatMap(({ runs }) => runs);
  const size =
    (allRuns.find((run) => run.font_size && !run.image) ?? allRuns.find((run) => run.font_size))?.font_size ?? 12;
  let extraLines = 0;
  const lines = paragraphs.flatMap(({ runs, line_height: fixedHeight }) => {
    let [text, lineHeight] = ["", 1];
    for (const run of runs) {
      if (run.image) {
        text += "x".repeat(Math.ceil(run.image.w / size / 0.6));
        lineHeight = Math.max(lineHeight, (((fixedHeight || run.font_size! * 1.2) * 1.4) / 1.2 / size) / 1.4);
      } else if (run.formula) {
        const [width, height] = measure(run.formula);
        text += "x".repeat(Math.ceil(width / 0.6));
        lineHeight = Math.max(lineHeight, height / 1.4);
      } else {
        text += run.text;
      }
    }
    extraLines += lineHeight - 1;
    return text ? text.split(/\r\n|[\n\r\v\f\x1c-\x1e\x85\u2028\u2029]/) : [];
  });
  const longest = Math.max(0, ...lines.map((line) => Array.from(line).length));
  return [
    Math.max(longest * (size * 0.6) + size * 0.6, size * 1.5),
    Math.max((Math.max(lines.length, 1) + extraLines) * size * 1.4, size * 1.2),
  ];
}

/** Tables, margins on the right, borders, and space within blocks. */
const NEEDS_LAYOUT = new RegExp(
  "<table|margin-right\\s*:\\s*[1-9.]|margin\\s*:\\s*[^\\s:;\"']+\\s+[1-9.]" +
  "|<(?:div|p)\\s[^<>]*\\bborder(?:-top|-right|-bottom|-left)?(?:-style)?\\s*:\\s*(?!none|hidden|0|initial|unset|medium)" +
  "|<(?:div|p)\\s[^<>]*\\bpadding(?:-top|-right|-bottom|-left)?\\s*:[^:;\"']*[1-9]",
  "i",
);

/** The format of a label, its text or HTML, and its alignment. */
function readSource(
  text: string, fontColor: string | null, style: StyleValues,
): [base: TextRun, text: string, align: "left" | "center" | "right"] {
  const flags = /^\d+$/.test(style.fontStyle ?? "") ? Number(style.fontStyle) : 0;
  const base = create(TextRun, {
    font_family: style.fontFamily || DEFAULT_FONT_FAMILY, font_size: parseNumber(style.fontSize), font_color: fontColor,
    bold: (flags & 1) !== 0, italic: (flags & 2) !== 0, underline: (flags & 4) !== 0, strike: (flags & 8) !== 0,
  });

  if (style.noLabel === "1") text = "";
  text = text.replaceAll("\r\n", "\n");

  const given = (style.align ?? "").toLowerCase();
  return [base, text, given === "left" || given === "right" ? given : "center"];
}

/** Labels without html=1 are plain text, in which tags and entities stay as typed. */
const isHtml = (style: StyleValues) => style.html === "1";

/** draw.io shows new lines in HTML labels as line breaks unless nl2Br=0. */
const breaksLines = (style: StyleValues) => !isHtml(style) || style.nl2Br !== "0";

function parseLabel(text: string, style: StyleValues): Element {
  if (!isHtml(style)) text = text.replaceAll("&", "&amp;").replaceAll("<", "&lt;");
  const root = parseHtml(breaksLines(style) ? text.replaceAll("\n", "<br>") : text);
  dropHidden(root);
  return root;
}

/** Convert the label of a cell to paragraphs. */
export function readText(source: string, fontColor: string | null, styleText: string): TextParagraph[] {
  const style = parseStyle(styleText);
  const [base, content, align] = readSource(source, fontColor, style);
  let text = content;
  let paragraphs: TextParagraph[] = [];
  if (isHtml(style) && /[<&]/.test(text)) {
    paragraphs = htmlToParagraphs(parseLabel(text, style), base, align);
    if (!paragraphs.length) text = parseLabel(text, style).textContent!.trim();
  }
  if (!paragraphs.length && text) {
    // One paragraph per line: PowerPoint ignores new line characters inside a run
    paragraphs = (breaksLines(style) ? text.split("\n") : [text]).map((line) =>
      create(TextParagraph, {
        align, runs: [create(TextRun, { ...base, text: collapseSpace(line).replace(/^ | $/g, "") })],
      }),
    );
  }
  return reserveSpace(readFormulas(paragraphs));
}

/**
 * Return the texts of a label in HTML that is more than lines of text, or nothing if there are only lines.
 * They go where the label is, which has the same content as a single text.
 */
export function placeHtml(
  label: Label, source: string, style: CellStyle, fontColor = style.fontColor,
): Label[] {
  const { values } = style;
  const [base, text, align] = readSource(source, fontColor, values);
  const isVertical = label.direction.startsWith("vertical");
  // Other text gets a box of its size only if its lines run from left to right
  const needsBox = (label.border !== null || !label.w) && (label.vertical || isVertical);
  if (!(isHtml(values) && NEEDS_LAYOUT.test(text)) && !needsBox) return [];
  const [top, left, bottom, right] = label.insets;
  const [w, h] = [label.w - left - right, label.h - top - bottom];
  const { background, border, border_width, opacity, shadow } = label;
  const finish = (paragraphs: TextParagraph[]) => {
    const finished = reserveSpace(readFormulas(applyDefaults(paragraphs, base)));
    if (isVertical) for (const run of finished.flatMap(({ runs }) => runs)) run.image = null;
    return finished;
  };
  const texts = layOutHtml(parseLabel(text, values), withoutFlags(base), {
    // The label of a connector is on a point
    w: label.w ? Math.max(w, 1) : w, h: label.h ? Math.max(h, 1) : h, align,
    verticalAlign: label.vertical_align, wraps: label.w > 0 && style.wordWrap,
    fillsWidth: values.overflow === "fill" || values.overflow === "width", fillsHeight: values.overflow === "fill",
    direction: label.direction, isTurned: label.vertical, fill: background,
    border: border === null ? null : [border_width, border, null],
  }, finish);
  return texts.map((item) => placeImages(create(Label, {
    ...item, x: item.x + label.x + left, y: item.y + label.y + top, opacity, shadow,
  })));
}

/** The direction of a text for the value of textDirection. "auto" goes by the first letter, even in a tag. */
function getDirection(name: string | undefined, source: string): Label["direction"] {
  if (name === "auto") {
    return (/[A-Za-z\u0590-\u08ff]/.exec(source)?.[0] ?? "") > "z" ? "rtl" : "ltr";
  }
  return name === "rtl" || name === "vertical-rl" || name === "vertical-lr" ? name : "ltr";
}

/** Set what applies to the whole text of a cell. */
export function formatLabel(label: Label, source: string, style: CellStyle): Label {
  const { values } = style;
  label.border = parseColor(values.labelBorderColor);
  if (label.border) label.border_width = Math.max(style.number("labelBorderWidth", 1), 0);
  label.opacity = Math.min(Math.max(style.number("textOpacity", 100) / 100, 0), 1);
  if (values.textShadow === "1") label.shadow = style.shadow;
  label.direction = getDirection(values.textDirection, source);
  if (label.direction.startsWith("vertical") && values.html !== "1") label.direction = "ltr"; // as in draw.io
  const runs = label.paragraphs.flatMap((paragraph) => paragraph.runs).filter((run) => run.image);
  if (label.direction.startsWith("vertical")) for (const run of runs) run.image = null;
  return placeImages(label);
}
