/** Reads formulas in LaTeX. */
import { lookup } from "../data/lookup";
import { chemistryToLatex } from "./chemistry";
import {
  APPLY, SYMBOLS, FormulaError, character, element, fence, row, scripts, setAlphabet, symbol, table, upright, words,
  writeMath, type MathNode,
} from "./mathml";

export type ColorParser = (color: string) => string | null;

type Data = typeof SYMBOLS.latex;
const DATA: { [K in keyof Data]: Data[K] extends string[] ? string[] : Record<string, string> } = SYMBOLS.latex;
const SPACE = /(?:\s|%[^\n]*(?:\n|$))+/uy;
const TOKEN = /\\(?:[A-Za-z]+|.)|\d+(?:\.\d+)?|\.\d+|./suy;
const LINE_SPACE = /\s*\[[^\]]*\]/uy;

/** These end a part of a formula, so they are wrong anywhere else. */
const ENDS = ["", "}", "&", "\\\\", "\\cr", "\\end", "\\right", "\\middle"];
const ROW_ENDS = ["\\\\", "\\cr"];

const ALIGNED = ["align", "aligned", "alignat", "alignedat", "split", "eqnarray", "flalign"];
const CENTERED = ["gather", "gathered", "multline", "equation", "displaymath", "math"];
const CASES: Record<string, [string, string]> = { cases: ["{", ""], dcases: ["{", ""], rcases: ["", "}"] };
const FRACTIONS = ["frac", "dfrac", "tfrac", "cfrac"];
const BINOMIALS = ["binom", "dbinom", "tbinom"];
const BOXES: Record<string, string> = {
  boxed: "box", fbox: "box", cancel: "updiagonalstrike", bcancel: "downdiagonalstrike",
  xcancel: "updiagonalstrike downdiagonalstrike",
};
const REPEATED_COLUMNS = /\*\{([0-9]{1,2})\}\{([^{}]*)\}/g;
const COLUMN_SPACES = /[@!<>]\{[^{}]*\}/g;
const COLUMN_WIDTHS = /[pmb]\{[^{}]*\}/g;
const SIDES: Record<string, string> = { l: "left", c: "center", r: "right" };

/** A part of a formula, before its scripts are added. */
interface Atom {
  node: MathNode;
  /** Scripts go below and above. */
  hasLimits: boolean;
  isFunction: boolean;
}

function atom(node: MathNode, hasLimits = false, isFunction = false): Atom {
  return { node, hasLimits, isFunction };
}

class LatexParser {
  private position = 0;

  constructor(private source: string, private isBlock: boolean, private parseColor: ColorParser) {}

  read(): MathNode {
    const lines: MathNode[] = [];
    do lines.push(row(this.readUntil("", ...ROW_ENDS)));
    while (ROW_ENDS.includes(this.next()));
    if (lines.length > 1 && !lines.at(-1)!.children.length && !lines.at(-1)!.text) lines.pop();
    return lines.length === 1 ? lines[0] : table(lines.map((line) => [line]));
  }

  // ---- tokens and arguments ----
  private match(pattern: RegExp): string {
    pattern.lastIndex = this.position;
    return pattern.exec(this.source)?.[0] ?? "";
  }

  /** The next command or character, or an empty text at the end. */
  private peek(): string {
    this.position += this.match(SPACE).length;
    return this.match(TOKEN);
  }

  private next(): string {
    const token = this.peek();
    this.position += token.length;
    return token;
  }

  /** Read a group in braces, or a single character or command. */
  private readArgument(isBlock = false): MathNode {
    const before = this.isBlock;
    this.isBlock = isBlock;
    let token = this.next();
    let result: MathNode;
    if (token === "{") {
      result = row(this.readUntil("}"));
      this.next();
    } else if (ENDS.includes(token)) {
      throw new FormulaError("An argument is missing");
    } else {
      if (/^\p{Nd}/u.test(token)) {
        this.position -= token.length - 1;
        token = token[0];
      }
      result = this.readAtom(token)?.node ?? element("mrow");
    }
    this.isBlock = before;
    return result;
  }

  /** Read an argument without looking at what it means. */
  private readText(): string {
    const token = this.next();
    if (token !== "{") return token;
    const start = this.position;
    for (let depth = 1; depth;) {
      const part = this.match(TOKEN);
      if (!part) throw new FormulaError("A brace is missing");
      this.position += part.length;
      depth += part === "{" ? 1 : part === "}" ? -1 : 0;
    }
    return this.source.slice(start, this.position - 1);
  }

  /** Read an argument in square brackets, if there is one. */
  private readOption(): MathNode | null {
    if (this.peek() !== "[") return null;
    this.next();
    const result = row(this.readUntil("]"));
    this.next();
    return result;
  }

  // ---- rows ----
  /** Read everything up to one of the given tokens, which stays the next one. */
  private readUntil(...ends: string[]): MathNode[] {
    const nodes: MathNode[] = [];
    let followsFunction = false;
    while (!ends.includes(this.peek())) {
      const token = this.next();
      const name = token.slice(1);
      if (ENDS.includes(token)) throw new FormulaError(`Misplaced ${token || "end"}`);
      if (token === "\\over" || token === "\\atop" || token === "\\choose") {
        const line: Record<string, string> = name === "over" ? {} : { linethickness: "0" };
        const fraction = element("mfrac", [row(nodes), row(this.readUntil(...ends))], line);
        return [name === "choose" ? fence("(", [fraction], ")") : fraction];
      }
      const alphabet = name.length <= 4 ? lookup(DATA.alphabets, name) : undefined;
      // Applies to all that follows, such as \bf
      if (alphabet) return [...nodes, setAlphabet(element("mrow", this.readUntil(...ends)), alphabet)];
      const part = this.readWithScripts(token);
      if (!part) continue;
      if (followsFunction && part.node.tag !== "mo" && part.node.tag !== "mspace") nodes.push(symbol("mo", APPLY));
      nodes.push(part.node);
      followsFunction = part.isFunction;
    }
    return nodes;
  }

  private readWithScripts(token: string): Atom | null {
    let part: Atom | null;
    if (token === "^" || token === "_" || token === "'") {
      this.position -= 1;
      part = atom(element("mrow"));
    } else {
      part = this.readAtom(token);
    }
    if (!part) return null;
    let lower: MathNode | null = null;
    const upper: MathNode[] = [];
    let hasUpper = false;
    while (["^", "_", "'", "\\limits", "\\nolimits"].includes(this.peek())) {
      const mark = this.next();
      if (mark === "'") {
        upper.push(symbol("mo", "′"));
      } else if (mark === "^" && !hasUpper) {
        upper.push(this.readArgument());
        hasUpper = true;
      } else if (mark === "_" && !lower) {
        lower = this.readArgument();
      } else if (mark === "^" || mark === "_") {
        throw new FormulaError("Double script");
      } else {
        part.hasLimits = mark === "\\limits";
      }
    }
    part.node = scripts(part.node, lower, upper.length ? row(upper) : null, part.hasLimits);
    return part;
  }

  // ---- single parts ----
  /** Return what a token stands for, with its arguments. Some only change the layout. */
  private readAtom(token: string): Atom | null {
    if (token === "{") {
      const node = element("mrow", this.readUntil("}"));
      this.next();
      return atom(node);
    }
    if (token === "~") return atom(element("mspace", [], { width: "0.25em" }));
    if (token[0] !== "\\") {
      return atom(Array.from(token).length > 1 ? symbol("mn", token) : character(token));
    }
    const name = token.slice(1);
    const find = (kind: "letters" | "operators" | "symbols" | "large" | "integrals" | "limits" | "spaces") =>
      lookup(DATA[kind], name);
    let text = find("letters");
    if (text) return atom(symbol("mi", text));
    if ((text = find("operators"))) return atom(symbol("mo", text));
    if ((text = find("symbols"))) return atom(upright(text));
    if ((text = find("large"))) return atom(symbol("mo", text), this.isBlock);
    if ((text = find("integrals"))) return atom(symbol("mo", text));
    if (DATA.functions.includes(name)) return atom(symbol("mi", name), false, true);
    if ((text = find("limits"))) return atom(symbol("mi", text), this.isBlock, true);
    if ((text = find("spaces"))) return atom(element("mspace", [], { width: text }));
    if (DATA.ignored.includes(name)) {
      if (name === "displaystyle" || name === "textstyle") this.isBlock = name === "displaystyle";
      return null;
    }
    return this.readCommand(name);
  }

  /** Read a command with arguments. */
  private readCommand(name: string): Atom | null {
    if (FRACTIONS.includes(name)) {
      const isBlock = name === "dfrac" || name === "cfrac";
      return atom(element("mfrac", [this.readArgument(isBlock), this.readArgument(isBlock)]));
    }
    if (BINOMIALS.includes(name)) {
      const fraction = element("mfrac", [this.readArgument(), this.readArgument()], { linethickness: "0" });
      return atom(fence("(", [fraction], ")"));
    }
    if (name === "sqrt") {
      const degree = this.readOption();
      const content = this.readArgument(this.isBlock);
      return atom(degree ? element("mroot", [content, degree]) : element("msqrt", [content]));
    }
    const above = lookup(DATA.accents, name);
    const mark = above ?? lookup(DATA.under, name);
    if (mark) {
      const parts = [this.readArgument(this.isBlock), symbol("mo", mark)];
      const attributes: Record<string, string> = above ? { accent: "true" } : { accentunder: "true" };
      const node = element(above ? "mover" : "munder", parts, attributes);
      return atom(node, /(brace|bracket|paren)$/.test(name));
    }
    const arrow = lookup(DATA.arrows, name);
    if (arrow) {
      const below = this.readOption();
      return atom(scripts(symbol("mo", arrow, { stretchy: "true" }), below, this.readArgument(), true));
    }
    const alphabet = lookup(DATA.alphabets, name);
    if (alphabet) return atom(setAlphabet(this.readArgument(this.isBlock), alphabet));
    const text = lookup(DATA.texts, name);
    if (text !== undefined) return atom(this.readWords(text));
    const box = lookup(BOXES, name);
    if (box) return atom(element("menclose", [this.readArgument(this.isBlock)], { notation: box }));

    switch (name) {
      case "operatorname": {
        const hasLimits = this.peek() === "*";
        if (hasLimits) this.next();
        const node = setAlphabet(element("mrow", [this.readArgument()]), "normal");
        return atom(row(node.children), hasLimits && this.isBlock, true);
      }
      case "overset":
      case "stackrel":
      case "underset": {
        const label = this.readArgument();
        return atom(element(name === "underset" ? "munder" : "mover", [this.readArgument(this.isBlock), label]));
      }
      case "phantom":
        return atom(element("mphantom", [this.readArgument(this.isBlock)]));
      case "color":
      case "textcolor": {
        const color = this.parseColor(this.readText());
        const content = this.readArgument(this.isBlock);
        return atom(color ? element("mstyle", [content], { mathcolor: `#${color}` }) : content);
      }
      case "left":
        return atom(this.readFence());
      case "begin":
        return atom(this.readEnvironment());
      case "substack":
        return atom(new LatexParser(this.readText(), false, this.parseColor).read());
      case "ce":
        return atom(new LatexParser(chemistryToLatex(this.readText()), false, this.parseColor).read());
      case "not": {
        const node = this.readArgument();
        if (node.tag !== "mo" && node.tag !== "mi") throw new FormulaError("\\not needs a symbol");
        node.text = `${node.text}\u0338`.normalize("NFC");
        return atom(node);
      }
      case "mathop":
        return atom(this.readArgument(), this.isBlock);
      case "bmod": {
        const space = () => element("mspace", [], { width: "0.222em" });
        return atom(element("mrow", [space(), symbol("mi", "mod"), space()]));
      }
      case "pmod":
      case "mod":
      case "pod": {
        let nodes = name === "pod" ? [] : [symbol("mi", "mod"), element("mspace", [], { width: "0.333em" })];
        nodes.push(this.readArgument());
        if (name !== "mod") nodes = [symbol("mo", "("), ...nodes, symbol("mo", ")")];
        return atom(element("mrow", [element("mspace", [], { width: "1em" }), ...nodes]));
      }
      case "label":
        this.readText();
        return null;
    }
    throw new FormulaError(`\\${name} is not supported`);
  }

  /** Read text, in which parts between $ are formulas again. */
  private readWords(alphabet: string): MathNode {
    const nodes: MathNode[] = [];
    for (const [index, part] of this.readText().split("$").entries()) {
      if (index % 2) {
        nodes.push(new LatexParser(part, false, this.parseColor).read());
      } else if (part) {
        const text = part.replace(/\s+/gu, " ").replace(/\\([%$#&_{} ])/g, "$1");
        if (text.includes("\\")) throw new FormulaError("Commands in texts are not supported");
        const node = words(text.replace(/[{}]/g, ""));
        if (alphabet) node.attributes.mathvariant = alphabet;
        nodes.push(node);
      }
    }
    return row(nodes);
  }

  /** Read a bracket after \left, \middle or \right. */
  private readDelimiter(): string {
    const token = this.next();
    if (token === ".") return "";
    if (token === "<") return "⟨";
    if (token === ">") return "⟩";
    if (token.length === 1 && "()[]|/".includes(token)) return token;
    const bracket = lookup(DATA.operators, token.slice(1));
    if (bracket) return bracket;
    throw new FormulaError("Unknown bracket");
  }

  private readFence(): MathNode {
    const opening = this.readDelimiter();
    const parts = [row(this.readUntil("\\middle", "\\right"))];
    const separators: string[] = [];
    while (this.next() === "\\middle") {
      separators.push(this.readDelimiter());
      parts.push(row(this.readUntil("\\middle", "\\right")));
    }
    return fence(opening, parts, this.readDelimiter(), separators);
  }

  /** Read the format of the columns of an array. Returns attributes, and the lines to the left and right. */
  private readColumns(): [attributes: Record<string, string>, edges: string[]] {
    const text = this.readText()
      .replace(REPEATED_COLUMNS, (_, count: string, columns: string) => columns.repeat(Number(count)))
      .replace(COLUMN_SPACES, "").replace(COLUMN_WIDTHS, "l");
    const sides: string[] = [];
    const lines = new Set<number>();
    for (const char of text) {
      const side = lookup(SIDES, char);
      if (side) sides.push(side);
      else if (char === "|") lines.add(sides.length);
    }
    const attributes: Record<string, string> = { columnalign: sides.join(" ") };
    const inner = sides.slice(1).map((_, index) => (lines.has(index + 1) ? "solid" : "none"));
    if (inner.includes("solid")) attributes.columnlines = inner.join(" ");
    return [attributes, [lines.has(0) ? "|" : "", sides.length && lines.has(sides.length) ? "|" : ""]];
  }

  private readEnvironment(): MathNode {
    const readName = () => this.readText().replace(/\*+$/, "");
    const name = readName();
    const matrix = lookup(DATA.matrices, name);
    const cases = lookup(CASES, name);
    const isAligned = ALIGNED.includes(name);
    const isCentered = CENTERED.includes(name);
    let attributes: Record<string, string> = {};
    let edges = ["", ""];
    if (name === "array" || name === "subarray") {
      [attributes, edges] = this.readColumns();
    } else if (name === "alignat" || name === "alignedat") {
      this.readText();
    } else if (matrix === undefined && !isAligned && !isCentered && !cases) {
      throw new FormulaError(`${name} is not supported`);
    }
    const before = this.isBlock;
    this.isBlock = isAligned || isCentered;
    const rows: MathNode[][] = [[]];
    for (let end = ""; end !== "\\end";) {
      rows.at(-1)!.push(row(this.readUntil("&", "\\end", ...ROW_ENDS)));
      end = this.next();
      if (ROW_ENDS.includes(end)) {
        rows.push([]);
        this.position += this.match(LINE_SPACE).length;
      }
    }
    if (readName() !== name) throw new FormulaError("Environments overlap");
    this.isBlock = before;
    const last = rows.at(-1)!;
    if (rows.length > 1 && last.length === 1 && last[0].tag === "mrow" && !last[0].children.length) rows.pop();

    if (isAligned) {
      const sides = name === "eqnarray" ? ["right", "center", "left"] : ["right", "left"];
      const count = Math.max(...rows.map((cells) => cells.length));
      attributes = {
        columnalign: Array.from({ length: count }, (_, index) => sides[index % sides.length]).join(" "),
        columnspacing: "0em",
      };
    } else if (isCentered && rows.length === 1 && rows[0].length === 1) {
      return rows[0][0];
    } else if (cases) {
      attributes.columnalign = "left";
    }
    const content = table(rows, attributes);
    if (cases) return fence(cases[0], [content], cases[1]);
    if (edges[0] || edges[1]) return fence(edges[0], [content], edges[1]);
    return matrix ? fence(matrix[0], [content], matrix[1]) : content;
  }
}

/**
 * Convert a formula to MathML. Throws an error if that is not possible.
 *
 * The source has nothing around it, such as $$. "isBlock" is for formulas that have a line of their own.
 * The color parser returns RRGGBB, or null if a color is unknown.
 */
export function latexToMathml(source: string, isBlock: boolean, parseColor: ColorParser): string {
  return writeMath(new LatexParser(source, isBlock, parseColor).read(), isBlock);
}
