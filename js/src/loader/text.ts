/** Reads the labels of draw.io cells, which are plain text or HTML. */
import { parseHtml, unescapeHtml } from "../dom";
import { DEFAULT_FONT_FAMILY } from "../fonts";
import { create, TextParagraph, TextRun } from "../model/model";
import { parseNumber } from "../numbers";
import { htmlToParagraphs } from "./html_text";
import { parseStyle } from "./style";

/** Estimate the size of a text (px) from its content and font size. */
export function estimateTextSize(paragraphs: TextParagraph[]): [width: number, height: number] {
  if (!paragraphs.length) return [10, 10];
  const lines = paragraphs.flatMap(({ runs }) => {
    const text = runs.map((run) => run.text).join("");
    return text ? text.split(/\r\n|[\n\r\v\f\x1c-\x1e\x85\u2028\u2029]/) : [];
  });
  const size = paragraphs.flatMap(({ runs }) => runs).find((run) => run.font_size)?.font_size ?? 12;
  const longest = Math.max(0, ...lines.map((line) => Array.from(line).length));
  return [
    Math.max(longest * (size * 0.6) + size * 0.6, size * 1.5),
    Math.max(Math.max(lines.length, 1) * size * 1.4, size * 1.2),
  ];
}

/** Convert the label of a cell to paragraphs. */
export function readText(text: string, fontColor: string | null, styleText: string): TextParagraph[] {
  const style = parseStyle(styleText);
  if (style.noLabel === "1") return [];
  const flags = /^\d+$/.test(style.fontStyle ?? "") ? Number(style.fontStyle) : 0;
  const base = create(TextRun, {
    font_family: style.fontFamily || DEFAULT_FONT_FAMILY, font_size: parseNumber(style.fontSize), font_color: fontColor,
    bold: (flags & 1) !== 0, italic: (flags & 2) !== 0, underline: (flags & 4) !== 0, strike: (flags & 8) !== 0,
  });

  // Decode HTML entities. Labels without html=1 are plain text, where "&nbsp;" stays as typed.
  if (style.html === "1" || /&(lt|gt|amp);/.test(text)) text = unescapeHtml(text);
  text = text.replaceAll("\r\n", "\n");

  let paragraphs: TextParagraph[] = [];
  if (text.includes("<") && text.includes(">")) {
    // draw.io shows new lines in HTML labels as line breaks unless nl2Br=0
    paragraphs = htmlToParagraphs(parseHtml(style.nl2Br === "0" ? text : text.replaceAll("\n", "<br>")), base);
    if (!paragraphs.length) text = parseHtml(text).textContent ?? "";
  }
  if (!paragraphs.length && text) {
    // One paragraph per line: PowerPoint ignores new line characters inside a run
    paragraphs = text.split("\n").map((line) =>
      create(TextParagraph, { runs: [create(TextRun, { ...base, text: line })] }),
    );
  }
  const align = (style.align ?? "").toLowerCase();
  for (const paragraph of paragraphs) paragraph.align = align === "left" || align === "right" ? align : "center";
  return paragraphs;
}
