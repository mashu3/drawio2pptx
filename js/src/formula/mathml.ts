/** Builds formulas in MathML, the form in which the model keeps them. */
import { parseXml } from "../dom";
import symbols from "../../../drawio2pptx/formula/symbols.json";

export const SYMBOLS = symbols;

/** Goes between a function and what it is applied to. */
export const APPLY = "\u2061";

/** An element of MathML. It has either children or text. */
export interface MathNode {
  tag: string;
  attributes: Record<string, string>;
  children: MathNode[];
  text: string;
}

/** The formula has an error, or something that is not supported. */
export class FormulaError extends Error {}

export function element(tag: string, children: MathNode[] = [], attributes: MathNode["attributes"] = {}): MathNode {
  return { tag, attributes, children, text: "" };
}

/** Create an identifier (mi), a number (mn), an operator (mo) or a text (mtext). */
export function symbol(tag: string, text: string, attributes: MathNode["attributes"] = {}): MathNode {
  return { tag, attributes, children: [], text };
}

export function upright(text: string): MathNode {
  return symbol("mi", text, { mathvariant: "normal" });
}

/** A text. Its spaces count, unlike others in MathML. */
export function words(text: string): MathNode {
  return symbol("mtext", text.replaceAll(" ", "\u00a0"));
}

export function row(nodes: MathNode[]): MathNode {
  return nodes.length === 1 ? nodes[0] : element("mrow", nodes);
}

/** What a character stands for that has no special meaning. */
export function character(char: string): MathNode {
  const code = char.codePointAt(0)!;
  if (code > 0x2e7f && code < 0x1d400) return symbol("mtext", char);
  if (/\p{L}/u.test(char)) return symbol("mi", char);
  return symbol(/\p{Nd}/u.test(char) ? "mn" : "mo", char === "-" ? "−" : char === "*" ? "∗" : char);
}

/** Put brackets around something that are as high as it is. */
export function fence(opening: string, parts: MathNode[], closing: string, separators: string[] = []): MathNode {
  const inner = parts.flatMap((part, index) =>
    index ? [symbol("mo", separators[index - 1], { separator: "true" }), part] : [part]);
  const bracket = (text: string) => symbol("mo", text, { fence: "true" });
  return element("mrow", [bracket(opening), ...inner, bracket(closing)]);
}

/** Add something below and above, or next to it. */
export function scripts(base: MathNode, lower: MathNode | null, upper: MathNode | null, hasLimits: boolean): MathNode {
  if (!lower && !upper) return base;
  const [below, above, both] = hasLimits ? ["munder", "mover", "munderover"] : ["msub", "msup", "msubsup"];
  if (!upper) return element(below, [base, lower!]);
  return lower ? element(both, [base, lower, upper]) : element(above, [base, upper]);
}

export function table(rows: MathNode[][], attributes: MathNode["attributes"] = {}): MathNode {
  return element(
    "mtable", rows.map((cells) => element("mtr", cells.map((cell) => element("mtd", [cell])))), attributes,
  );
}

function descendants(node: MathNode): MathNode[] {
  return [node, ...node.children.flatMap(descendants)];
}

/** Set the alphabet of all letters, such as "bold". Upright letters that follow each other become a word. */
export function setAlphabet(root: MathNode, name: string): MathNode {
  const nodes = descendants(root);
  for (const node of nodes) {
    if (node.tag === "mtext" && name.startsWith("bold")) node.attributes.mathvariant = "bold";
    if (node.tag !== "mi" && node.tag !== "mn") continue;
    if (name === "italic" || (name === "normal" && node.tag === "mn")) delete node.attributes.mathvariant;
    else node.attributes.mathvariant = name;
  }
  if (name !== "normal") return root;
  for (const parent of nodes) {
    if (parent !== root && parent.tag !== "mrow") continue;
    const children: MathNode[] = [];
    for (const node of parent.children) {
      const previous = children.at(-1);
      if (previous?.tag === "mi" && node.tag === "mi") previous.text += node.text;
      else children.push(node);
    }
    parent.children = children;
  }
  return root;
}

function escape(text: string): string {
  return text.replaceAll("&", "&amp;").replaceAll("<", "&lt;").replaceAll(">", "&gt;");
}

function toText({ tag, attributes, children, text }: MathNode): string {
  const quote = (value: string) => `"${escape(value).replaceAll('"', "&quot;")}"`;
  const start = [tag, ...Object.entries(attributes).map(([name, value]) => `${name}=${quote(value)}`)].join(" ");
  const content = escape(text) + children.map(toText).join("");
  return content ? `<${start}>${content}</${tag}>` : `<${start}/>`;
}

/** Return a formula as text. */
export function writeMath(content: MathNode, isBlock: boolean): string {
  return toText(element("math", [content], isBlock ? { display: "block" } : {}));
}

/** Read what writeMath has written. */
export function readMath(text: string): MathNode {
  const convert = (node: Element): MathNode => {
    const children = Array.from(node.children, convert);
    const attributes = Object.fromEntries(Array.from(node.attributes, ({ name, value }) => [name, value]));
    return { tag: node.tagName, attributes, children, text: children.length ? "" : node.textContent ?? "" };
  };
  return convert(parseXml(text)!);
}

/** Whether this is a formula that has a line of its own. */
export function isBlock(formula: string | null): boolean {
  return formula?.startsWith('<math display="block"') ?? false;
}
