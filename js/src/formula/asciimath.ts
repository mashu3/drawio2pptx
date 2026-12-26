/** Reads formulas in AsciiMath. */
import { lookup } from "../data/lookup";
import type { ColorParser } from "./latex";
import {
  APPLY, SYMBOLS, FormulaError, character, element, fence, row, scripts, setAlphabet, symbol, table, upright, words,
  writeMath, type MathNode,
} from "./mathml";

const DATA = SYMBOLS.asciimath;
const NUMBER = /\d+(?:\.\d+)?|\.\d+/y;
const PAIRS: Record<string, string> = { "(": ")", "[": "]", "{": "}" };

/** What the names stand for. Names of later kinds win over the same name before. */
const KIND_NAMES = [
  "letters", "symbols", "operators", "large", "integrals", "words", "functions", "limits", "left", "right", "around",
  "accents", "under", "alphabets", "spaces", "others",
] as const;
const KINDS = new Map<string, Kind>(KIND_NAMES.flatMap((kind) => {
  const names = DATA[kind];
  return (Array.isArray(names) ? names : Object.keys(names)).map((name): [string, Kind] => [name, kind]);
}));
const LONGEST = Math.max(...Array.from(KINDS.keys(), (name) => name.length));

type Kind = (typeof KIND_NAMES)[number] | "end" | "number" | "character";
type Token = [kind: Kind, text: string];

class AsciiMathParser {
  private position = 0;

  constructor(private source: string, private parseColor: ColorParser) {}

  // ---- tokens ----
  private peek(): Token {
    while (/^\s/u.test(this.source.charAt(this.position))) this.position += 1;
    const rest = this.source.slice(this.position, this.position + LONGEST);
    if (!rest) return ["end", ""];
    for (let length = rest.length; length > 0; length--) {
      const kind = KINDS.get(rest.slice(0, length));
      if (kind) return [kind, rest.slice(0, length)];
    }
    NUMBER.lastIndex = this.position;
    const number = NUMBER.exec(this.source);
    return number ? ["number", number[0]] : ["character", String.fromCodePoint(rest.codePointAt(0)!)];
  }

  private next(): Token {
    const token = this.peek();
    this.position += token[1].length;
    return token;
  }

  /** Read the text of an argument in brackets. */
  private readText(): string {
    this.peek();
    const closing = lookup(PAIRS, this.source.charAt(this.position));
    const end = closing ? this.source.indexOf(closing, this.position) : -1;
    if (end < 0) throw new FormulaError("A text is missing");
    const text = this.source.slice(this.position + 1, end);
    this.position = end + 1;
    return text;
  }

  // ---- the formula ----
  read(): MathNode {
    const nodes = this.readRow();
    while (this.peek()[0] !== "end") { // A bracket that was not opened
      nodes.push(symbol("mo", lookup<string>(DATA.right, this.next()[1])!), ...this.readRow());
    }
    return row(nodes);
  }

  /** Read up to the end or a closing bracket, or up to the second | of |x|. */
  private readRow(isAbsolute = false): MathNode[] {
    const nodes: MathNode[] = [];
    const isEnd = ([kind]: Token) => kind === "end" || kind === "right";
    while (!isEnd(this.peek()) && !(isAbsolute && this.peek()[1] === "|")) {
      let node = this.readWithScripts();
      if (this.peek()[1] === "/") {
        this.next();
        const divisor = isEnd(this.peek()) ? element("mrow") : this.readWithScripts();
        node = element("mfrac", [unwrap(node), unwrap(divisor)]);
      }
      nodes.push(node);
    }
    return nodes;
  }

  private readWithScripts(): MathNode {
    const [kind, name] = this.peek();
    const node = this.readSimple();
    if (kind === "functions" || kind === "limits") return this.apply(this.addScripts(node, kind === "limits"));
    return this.addScripts(node, kind === "large" || ["ubrace", "underbrace", "obrace", "overbrace"].includes(name));
  }

  private addScripts(node: MathNode, hasLimits: boolean): MathNode {
    const lower = this.peek()[1] === "_" ? this.readScript() : null;
    const upper = this.peek()[1] === "^" ? this.readScript() : null;
    return scripts(node, lower, upper, hasLimits);
  }

  private readScript(): MathNode {
    this.next();
    if (this.peek()[1] === "-") {
      this.next();
      return element("mrow", [symbol("mo", "−"), unwrap(this.readSimple())]);
    }
    return unwrap(this.readSimple());
  }

  /** Add what a function is applied to. */
  private apply(node: MathNode): MathNode {
    const [kind, name] = this.peek();
    if (["end", "right", "operators"].includes(kind) || ["/", "|", ",", "+", "="].includes(name)) return node;
    const content = this.readWithScripts();
    const isFence = content.tag === "mrow" && content.children[0]?.attributes.fence;
    return element("mrow", [node, ...(isFence ? [] : [symbol("mo", APPLY)]), content]);
  }

  /** Read a symbol, something in brackets, or a command with its arguments. */
  private readSimple(): MathNode {
    const [kind, name] = this.next();
    switch (kind) {
      case "end":
        return element("mrow");
      case "right":
        this.position -= name.length;
        return element("mrow");
      case "number":
        return symbol("mn", name);
      case "letters":
        return symbol("mi", lookup<string>(DATA.letters, name)!);
      case "symbols":
        return upright(lookup<string>(DATA.symbols, name)!);
      case "operators":
      case "large":
      case "integrals":
        return symbol("mo", lookup<string>(DATA[kind], name)!);
      case "words":
        return words(` ${name} `);
      case "functions":
        return symbol("mi", name);
      case "limits":
        return symbol("mi", lookup<string>(DATA.limits, name)!);
      case "spaces":
        return element("mspace", [], { width: lookup<string>(DATA.spaces, name)! });
      case "left":
        return this.readBrackets(lookup<string>(DATA.left, name)!);
      case "character":
        break;
      default:
        return this.readCommand(kind, name);
    }
    if (name === "|") return this.readAbsolute();
    if (name === '"') {
      const found = this.source.indexOf('"', this.position);
      const end = found < 0 ? this.source.length : found;
      const text = this.source.slice(this.position, end);
      this.position = end + 1;
      return words(text);
    }
    if ((name === "f" || name === "g") && this.peek()[1] === "(") {
      return element("mrow", [symbol("mi", name), this.readSimple()]);
    }
    return character(name);
  }

  private readCommand(kind: Kind, name: string): MathNode {
    if (name === "text" || name === "mbox") return words(this.readText());
    if (name === "color") {
      const color = this.parseColor(this.readText());
      const content = unwrap(this.readSimple());
      return color ? element("mstyle", [content], { mathcolor: `#${color}` }) : content;
    }
    const content = unwrap(this.readSimple());
    if (kind === "around") {
      const brackets = lookup<string>(DATA.around, name)!;
      return fence(brackets[0], [content], brackets[1]);
    }
    if (kind === "accents") {
      return element("mover", [content, symbol("mo", lookup<string>(DATA.accents, name)!)], { accent: "true" });
    }
    if (kind === "under") {
      return element("munder", [content, symbol("mo", lookup<string>(DATA.under, name)!)], { accentunder: "true" });
    }
    if (kind === "alphabets") return setAlphabet(content, lookup<string>(DATA.alphabets, name)!);
    if (name === "sqrt") return element("msqrt", [content]);
    if (name === "cancel") return element("menclose", [content], { notation: "updiagonalstrike" });
    const second = unwrap(this.readSimple());
    if (name === "frac") return element("mfrac", [content, second]);
    if (name === "root") return element("mroot", [second, content]);
    return element(name === "underset" ? "munder" : "mover", [second, content]);
  }

  // ---- brackets ----
  private readBrackets(opening: string): MathNode {
    const content = this.readRow();
    const [kind, name] = this.next();
    if (kind === "end") return element("mrow", [symbol("mo", opening), ...content]); // The bracket is not closed
    const matrix = readMatrix(content);
    if (matrix && name === ":}") matrix.attributes.columnalign = "left"; // Cases
    return fence(opening, [matrix ?? row(content)], lookup<string>(DATA.right, name)!);
  }

  /** Read |x|. A single | is a symbol. */
  private readAbsolute(): MathNode {
    const start = this.position;
    const content = this.readRow(true);
    if (content.length && this.peek()[1] === "|") {
      this.next();
      return fence("|", [row(content)], "|");
    }
    this.position = start;
    return symbol("mo", "∣");
  }
}

function isFenced({ tag, children }: MathNode): boolean {
  return tag === "mrow" && children.length === 3 && children[0].attributes.fence !== undefined;
}

/** Remove the brackets that only show what belongs together. */
function unwrap(node: MathNode): MathNode {
  return isFenced(node) && lookup(PAIRS, node.children[0].text) ? node.children[1] : node;
}

/** Return a table for [a, b], [c, d], or null if it is something else. */
function readMatrix(content: MathNode[]): MathNode | null {
  const isComma = ({ tag, text }: MathNode) => tag === "mo" && text === ",";
  if (content.length < 3 || content.length % 2 === 0) return null;
  if (!content.every((node, index) => (index % 2 ? isComma(node) : isFenced(node)))) return null;
  const lines = content.filter((_, index) => index % 2 === 0);
  const brackets = new Set(lines.map(({ children }) => children[0].text + children[2].text));
  if (brackets.size > 1 || !(brackets.has("()") || brackets.has("[]"))) return null;
  const rows = lines.map(({ children: [, line] }) => {
    const cells: MathNode[][] = [[]];
    for (const node of line.tag === "mrow" ? line.children : [line]) {
      if (isComma(node)) cells.push([]);
      else cells.at(-1)!.push(node);
    }
    return cells.map(row);
  });
  return rows.every((cells) => cells.length === rows[0].length) ? table(rows) : null;
}

/** Convert a formula. See latexToMathml. */
export function asciimathToMathml(source: string, parseColor: ColorParser): string {
  return writeMath(new AsciiMathParser(source, parseColor).read(), false);
}
