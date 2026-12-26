/** Estimates the size of formulas. */
import { APPLY, readMath, type MathNode } from "./mathml";

/** Height of a line. */
const LINE = 1.2;
const SCRIPT = 0.7;
const WITH_PARTS = ["mfrac", "msub", "msup", "msubsup", "munder", "mover", "munderover", "mroot"];

type Size = [width: number, height: number];

const total = (values: number[]) => values.reduce((sum, value) => sum + value, 0);

/** Estimate the size of parts next to each other, relative to the font size. */
export function measureNodes(nodes: MathNode[]): Size {
  const sizes = nodes.map(measureNode);
  return [total(sizes.map(([width]) => width)), Math.max(LINE, ...sizes.map(([, height]) => height))];
}

function measureNode(node: MathNode): Size {
  const { tag, attributes, children, text } = node;
  if (tag === "mspace") return [parseFloat(attributes.width ?? "0"), 0];
  if (tag === "mi" || tag === "mn" || tag === "mtext") {
    const isWide = (char: string) => char > "\u2e7f" && char.codePointAt(0)! < 0x1d400;
    return [total(Array.from(text, (char) => (isWide(char) ? 1 : 0.55))), LINE];
  }
  if (tag === "mo") {
    if (text === "" || text === APPLY) return [0, LINE];
    return [attributes.fence || "()[]{},.!′".includes(text) ? 0.4 : 1, LINE];
  }
  if (tag === "mtable") {
    const rows = children.map((line) => line.children.map((cell) => measureNodes(cell.children)));
    const count = Math.max(0, ...rows.map((cells) => cells.length));
    const widthOf = (index: number) => Math.max(...rows.map((cells) => cells[index]?.[0] ?? 0));
    const widths = Array.from({ length: count }, (_, index) => widthOf(index));
    const lines = (attributes.rowlines ?? "").split(" ").filter((line) => line && line !== "none").length;
    return [
      total(widths) + (attributes.columnspacing ? 0 : 1) * Math.max(count - 1, 0),
      total(rows.map((cells) => Math.max(...cells.map(([, height]) => height)))) + 0.5 * lines,
    ];
  }
  if (WITH_PARTS.includes(tag)) {
    const [[width, height], ...others] = children.map(measureNode);
    if (tag === "mfrac") return [Math.max(width, others[0][0]) + 0.2, height + others[0][1]];
    if (tag === "mroot") return [width + 1, height + 0.2];
    if (attributes.accent || attributes.accentunder) return [width, height + 0.2];
    const scriptWidth = Math.max(...others.map((size) => size[0])) * SCRIPT;
    const scriptHeight = total(others.map((size) => size[1])) * SCRIPT;
    if (tag.startsWith("ms")) return [width + scriptWidth, height + scriptHeight / 2];
    return [Math.max(width, scriptWidth), height + scriptHeight];
  }
  const [width, height] = measureNodes(children);
  if (tag === "mpadded") return ["width" in attributes ? 0 : width, "height" in attributes ? 0 : height];
  return tag === "msqrt" ? [width + 0.8, height + 0.2] : [width, height];
}

/** How much larger the font of formulas is, so that its small letters are as high as those of the text around it. */
export const FONT_SCALE = 1.12;

/** Estimate the width and height of a formula in MathML, relative to the size of the text around it. */
export function measure(formula: string): Size {
  const [width, height] = measureNodes(readMath(formula).children);
  return [width * FONT_SCALE, height * FONT_SCALE];
}
