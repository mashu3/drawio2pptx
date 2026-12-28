/**
 * Finds the formulas in labels.
 *
 * draw.io looks for them in the finished label, where <br> does not end a formula, but other tags do. So they
 * are marked in the source of the labels, before those are taken apart, and turned into MathML after that.
 */
import { lookup } from "../data/lookup";
import { unescapeHtml } from "../dom";
import { asciimathToMathml } from "../formula/asciimath";
import { latexToMathml } from "../formula/latex";
import { FormulaError, isBlock } from "../formula/mathml";
import type { ConversionLogger } from "../logger";
import { create, TextParagraph, TextRun } from "../model/model";
import { parseColor } from "./color";

const LINE_END = /[ \t]*(<br\b[^>]*>|\n)/iy;
const START = /\\\$|\$\$|\\\(|\\\[|\\begin\{([A-Za-z]+\*?)\}|`/g;
const CLOSING: Record<string, string> = { "$$": "$$", "\\(": "\\)", "\\[": "\\]", "`": "`" };
const TAG = /<(?!br\b)[/!]?[A-Za-z]/gi;

/** Characters of a marked formula are moved to an area of Unicode that is not used by anything else. */
const OFFSET = 0xf0000;
const MARKED = /([\u{f0000}-\u{fffff}]+)/u;

/** Of formulas. */
const MAX_LENGTH = 10_000;
/** Of elements of MathML in others. */
const MAX_DEPTH = 150;
/** Formulas without an end in a label. */
const MAX_UNFINISHED = 200;

/** Find the next start of a formula. */
function findStart(label: string, position: number): RegExpExecArray | null {
  START.lastIndex = position;
  return START.exec(label);
}

/** Return where the formula ends, or null if there is none. In HTML, tags end the search. */
function findEnd(label: string, start: RegExpExecArray, isHtml = false): number | null {
  const [opening, name] = start;
  const closing = lookup(CLOSING, opening) ?? `\\end{${name}}`;
  const first = start.index + opening.length;
  let text = label.slice(first, first + MAX_LENGTH);
  TAG.lastIndex = 0;
  if (isHtml) text = text.slice(0, TAG.exec(text)?.index);
  const braces = opening === "`" ? [] : [...text.matchAll(/\\.|[{}]/gsu)];
  let [depth, index] = [0, 0];
  for (let end = text.indexOf(closing); end > 0; end = text.indexOf(closing, end + 1)) {
    for (; index < braces.length && braces[index].index < end; index++) {
      const [brace] = braces[index];
      depth += brace === "{" ? 1 : brace === "}" ? -1 : 0;
      if (depth < 0) return null;
    }
    if (depth === 0) return first + end + closing.length;
  }
  return null;
}

/** Return MathML unchanged. Throws if it has too many elements in others. */
function checkDepth(mathml: string): string {
  let depth = 0;
  for (const [, closing, empty] of mathml.matchAll(/<(\/?)[A-Za-z][^<>]*?(\/?)>/g)) {
    depth += closing ? -1 : empty ? 0 : 1;
    if (depth > MAX_DEPTH) throw new FormulaError("Too many parts in others");
  }
  return mathml;
}

/** Convert a formula with what is around it, such as $$, to MathML. */
function convertFormula(source: string): string {
  if (source.startsWith("`")) return checkDepth(asciimathToMathml(source.slice(1, -1), parseColor));
  const content = source.startsWith("\\begin") ? source : source.slice(2, -2);
  return checkDepth(latexToMathml(content, !source.startsWith("\\("), parseColor));
}

function canConvert(source: string): boolean {
  try {
    convertFormula(source);
    return true;
  } catch {
    return false;
  }
}

/** Mark the formulas in a label. Those that cannot be converted stay text. */
export function markFormulas(label: string, isHtml: boolean, logger: ConversionLogger): string {
  let result = "";
  let position = 0;
  let unfinished = 0;
  for (let start = findStart(label, 0); start && unfinished < MAX_UNFINISHED; start = findStart(label, position)) {
    result += label.slice(position, start.index);
    position = start.index + start[0].length;
    if (start[0] === "\\$") {
      result += "$";
      continue;
    }
    const end = findEnd(label, start, isHtml);
    if (end === null) {
      result += start[0];
      unfinished += 1;
      continue;
    }
    position = end;
    let source = label.slice(start.index, end);
    if (isHtml) source = unescapeHtml(source.replace(/<br\b[^>]*>/gi, "\n")).replaceAll("\u00a0", " ");
    if (!canConvert(source)) {
      logger.warn(`The formula ${source} is shown as its source`);
      result += label.slice(start.index, end);
      continue;
    }
    result += source.split("").map((char) => String.fromCodePoint(OFFSET + char.charCodeAt(0))).join("");
    // A line break after a formula with a line of its own makes an empty line
    LINE_END.lastIndex = position;
    const lineEnd = source.startsWith("\\(") || source.startsWith("`") ? null : LINE_END.exec(label);
    if (lineEnd) result += lineEnd[1];
  }
  return result + label.slice(position);
}

/** Return the parts of a run, in which marked formulas have become real ones. */
function splitRun(run: TextRun): TextRun[] {
  return run.text.split(MARKED).flatMap((part, index) => {
    // Empty lines and rules have no text
    if (index % 2 === 0) return part || !run.text ? [create(TextRun, { ...run, text: part })] : [];
    const text = Array.from(part, (char) => String.fromCharCode(char.codePointAt(0)! - OFFSET)).join("");
    const runs: TextRun[] = [];
    for (let position = 0; position < text.length;) {
      const start = findStart(text, position);
      const end = start?.index === position ? findEnd(text, start) : null;
      if (end === null) return [create(TextRun, { ...run, text: part })]; // A character of a font with icons
      const source = text.slice(position, end);
      runs.push(create(TextRun, { ...run, text: source, formula: convertFormula(source) }));
      position = end;
    }
    return runs;
  });
}

/** Give formulas a line of their own where they need it. */
function splitParagraph(paragraph: TextParagraph): TextParagraph[] {
  if (!paragraph.runs.some(({ formula }) => isBlock(formula))) return [paragraph];
  let lines: TextRun[][] = [[]];
  for (const run of paragraph.runs) {
    if (isBlock(run.formula)) lines.push([run], []);
    else lines.at(-1)!.push(run);
  }
  lines = lines.filter((runs) => runs.some((run) => run.image || run.text.trim()));
  return lines.map((runs, index) => create(TextParagraph, {
    ...paragraph, runs, bullet_style: index ? null : paragraph.bullet_style,
    space_before_pt: index ? 0 : paragraph.space_before_pt,
    space_after_pt: index === lines.length - 1 ? paragraph.space_after_pt : null,
  }));
}

/** Turn marked formulas into real ones. */
export function readFormulas(paragraphs: TextParagraph[]): TextParagraph[] {
  if (!paragraphs.some(({ runs }) => runs.some((run) => MARKED.test(run.text)))) return paragraphs;
  const result = paragraphs.flatMap((paragraph) =>
    splitParagraph(create(TextParagraph, { ...paragraph, runs: paragraph.runs.flatMap(splitRun) })));
  // Formulas with a line of their own have some space around them. PowerPoint ignores the one before them.
  const margins = result.map(({ runs: [run] }) => (run && isBlock(run.formula) ? (run.font_size || 12) * 0.75 : 0));
  for (const [index, line] of result.slice(0, -1).entries()) {
    const margin = Math.max(margins[index], margins[index + 1]);
    if (margin) line.space_after_pt = (line.space_after_pt ?? 0) + margin;
  }
  return result;
}
