/** Reads formulas in LaTeX. */
import { lookup } from "../data/lookup";
import { chemistryToLatex, unitToLatex } from "./chemistry";
import {
  APPLY, SYMBOLS, FormulaError, character, element, fence, row, scripts, setAlphabet, symbol, table, upright, words,
  writeMath, type MathNode,
} from "./mathml";

export type ColorParser = (color: string) => string | null;

const { macros: MACROS, ...LATEX } = SYMBOLS.latex;
type Data = typeof LATEX;
const DATA: { [K in keyof Data]: Data[K] extends string[] ? string[] : Record<string, string> } = LATEX;
const SPACE = /(?:\s|%[^\n]*(?:\n|$))+/uy;
const TOKEN = /\\(?:[A-Za-z]+|.)|\d+(?:\.\d+)?|\.\d+|./suy;
const OPTION = /\s*\[([^\]]*)\]/uy;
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
/** What goes between the two parts of a fraction, and its brackets. */
const DIVISIONS: Record<string, string> = { over: "", above: "", atop: "", choose: "()", brace: "{}", brack: "[]" };
const LINES: Record<string, string> = { "\\hline": "solid", "\\hdashline": "dashed" };

const LENGTH = /\s*([+-]?)\s*([0-9]*\.?[0-9]+)\s*(em|ex|pt|pc|px|mu|cm|mm|in)/uy;
/** Of a formula whose commands are replaced by what they stand for. */
const MAX_LENGTH = 20_000;
const UNITS: Record<string, number> = {
  em: 1, ex: 0.43, pt: 0.1, pc: 1.2, px: 0.0625, mu: 0.0556, cm: 2.845, mm: 0.2845, in: 7.227,
};

const NAME = /\s*\{?\s*\\([A-Za-z]+|.)\s*\}?/uy;
const COUNT = /\s*\[([0-9])\]/uy;
const PARAMETERS = /(?:\s*#[1-9])*/uy;
const PARAMETER = /(\\[A-Za-z]+)?#([1-9])/g;
const NOTATIONS: Record<string, string> = {
  box: "box", roundedbox: "box", updiagonalstrike: "updiagonalstrike", downdiagonalstrike: "downdiagonalstrike",
  horizontalstrike: "horizontalstrike", verticalstrike: "verticalstrike",
  left: "left", right: "right", top: "top", bottom: "bottom",
};

/** Commands that stand for other LaTeX, with the number of their arguments. Formulas can define their own. */
class Macros {
  private bodies = new Map<string, [count: number, body: string]>(
    Object.entries(MACROS).map(([name, [count, body]]) => [name, [Number(count), String(body)]]),
  );
  private count = 0;

  /** The number of arguments of a command, undefined if it is not one of these. */
  countOf(name: string): number | undefined {
    return this.bodies.get(name)?.[0];
  }

  define(name: string, count: number, body: string): void {
    this.bodies.set(name, [count, body]);
  }

  expand(name: string, values: string[]): string {
    this.count += 1;
    if (this.count > 1000) throw new FormulaError("A command stands for itself");
    return `${this.bodies.get(name)![1].replace(PARAMETER, (_, command: string | undefined, index: string) => {
      const value = values[Number(index) - 1];
      if (value === undefined) throw new FormulaError("Unknown argument");
      return (command ? `${command} ` : "") + value;
    })} `;
  }
}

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

  constructor(
    private source: string, private isBlock: boolean, private parseColor: ColorParser, private macros = new Macros(),
  ) {}

  /** Read another formula that is a part of this one. */
  private parse(source: string, isBlock = false): MathNode {
    return new LatexParser(source, isBlock, this.parseColor, this.macros).read();
  }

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

  private take(pattern: RegExp): RegExpExecArray | null {
    pattern.lastIndex = this.position;
    const match = pattern.exec(this.source);
    if (match) this.position += match[0].length;
    return match;
  }

  /** The next command or character, or an empty text at the end. Macros are replaced by what they stand for. */
  private peek(): string {
    for (;;) {
      this.take(SPACE);
      const token = this.match(TOKEN);
      const count = token[0] === "\\" ? this.macros.countOf(token.slice(1)) : undefined;
      if (count === undefined) return token;
      this.position += token.length;
      const values: string[] = [];
      while (values.length < count) values.push(this.readText());
      this.insert(this.macros.expand(token.slice(1), values));
    }
  }

  /** Put something before the rest of the formula. */
  private insert(source: string): void {
    this.source = source + this.source.slice(this.position);
    this.position = 0;
    if (this.source.length > MAX_LENGTH) throw new FormulaError("Too long");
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
      const brackets = token[0] === "\\" ? lookup(DIVISIONS, name) : undefined;
      if (brackets !== undefined) {
        if (name === "above") this.readLength();
        const line: Record<string, string> = name === "over" || name === "above" ? {} : { linethickness: "0" };
        const fraction = element("mfrac", [row(nodes), row(this.readUntil(...ends))], line);
        return [brackets ? fence(brackets[0], [fraction], brackets[1]) : fraction];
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
      case "left":
        return atom(this.readFence());
      case "begin":
        return atom(this.readEnvironment());
      case "substack":
        return atom(this.parse(this.readText()));
      case "ce":
        return atom(this.parse(chemistryToLatex(this.readText())));
      case "pu":
        return atom(this.parse(unitToLatex(this.readText())));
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
      case "color":
      case "textcolor":
      case "colorbox":
      case "fcolorbox":
      case "bbox":
        return atom(this.readColors(name));
      case "vphantom":
      case "hphantom":
      case "smash":
      case "rlap": {
        const content = this.readArgument(this.isBlock);
        const size: Record<string, string> =
          name === "vphantom" || name === "rlap" ? { width: "0" } : { height: "0", depth: "0" };
        return atom(element("mpadded", [name.endsWith("phantom") ? element("mphantom", [content]) : content], size));
      }
      case "hspace":
      case "mspace":
      case "kern":
      case "mkern":
      case "hskip":
      case "mskip": {
        const width = this.readLength();
        return width ? atom(element("mspace", [], { width: `${width}em` })) : null;
      }
      case "raise":
      case "lower": {
        const height = this.readLength() * (name === "raise" ? 1 : -1);
        const content = this.readArgument(this.isBlock);
        return atom(height ? element("mpadded", [content], { voffset: `${height}em` }) : content);
      }
      case "href": {
        const href = this.readText().replace(/\s+/gu, "");
        return atom(element("mstyle", [this.readArgument(this.isBlock)], { mathcolor: "#0000FF", href }));
      }
      case "genfrac": {
        const brackets = [this.readText().trim(), this.readText().trim()];
        const line: Record<string, string> =
          /^0*\.?0+(?![.0-9])/.test(this.readText().trim()) ? { linethickness: "0" } : {};
        this.readText();
        const fraction = element("mfrac", [this.readArgument(), this.readArgument()], line);
        if (!brackets[0] && !brackets[1]) return atom(fraction);
        const [opening, closing] = brackets
          .map((text) => new LatexParser(text || ".", false, this.parseColor).readDelimiter());
        return atom(fence(opening, [fraction], closing));
      }
      case "buildrel": {
        const mark = row(this.readUntil("\\over"));
        this.next();
        return atom(element("mover", [this.readArgument(this.isBlock), mark]));
      }
      case "root": {
        const degree = row(this.readUntil("\\of"));
        this.next();
        return atom(element("mroot", [this.readArgument(this.isBlock), degree]));
      }
      case "sideset": {
        const [left, right, operator] = [this.readText(), this.readText(), this.next()];
        this.insert(`{}${left}\\mathop{${operator}\\nolimits ${right}}`);
        return null;
      }
      case "mathchoice": {
        const choices = [this.readText(), this.readText(), this.readText(), this.readText()];
        return atom(this.parse(choices[this.isBlock ? 0 : 1], this.isBlock));
      }
      case "enclose": {
        const notations = this.readText().trim().split(/[\s,]+/).map((part) => lookup(NOTATIONS, part));
        if (notations.includes(undefined)) throw new FormulaError("Unknown notation");
        return atom(element("menclose", [this.readArgument(this.isBlock)], { notation: notations.join(" ") }));
      }
      case "unicode": {
        this.readOption();
        const code = /^\s*(?:[xX]([0-9A-Fa-f]{1,5})|([0-9]{1,6}))\s*$/.exec(this.readText());
        const number = code ? parseInt(code[1] ?? code[2], code[1] ? 16 : 10) : 0;
        if (number < 32 || (number >= 0xd800 && number < 0xe000) || number === 0xfffe || number === 0xffff) {
          throw new FormulaError("Unknown character");
        }
        return atom(words(String.fromCodePoint(number)));
      }
      case "tag": {
        const hasBrackets = this.peek() !== "*";
        if (!hasBrackets) this.next();
        const label = this.readText();
        const space = element("mspace", [], { width: "2em" });
        return atom(element("mrow", [space, words(hasBrackets ? `(${label})` : label)]));
      }
      case "newcommand":
      case "renewcommand":
      case "def":
      case "DeclareMathOperator":
        this.define(name);
        return null;
      case "label":
        this.readText();
        return null;
    }
    throw new FormulaError(`\\${name} is not supported`);
  }

  /** Read the definition of a command. */
  private define(kind: string): void {
    const star = this.source.startsWith("*", this.position) ? "*" : "";
    this.position += star.length;
    const name = this.take(NAME);
    if (!name) throw new FormulaError("A name is missing");
    const count = kind === "def"
      ? this.take(PARAMETERS)![0].split("#").length - 1 : Number(this.take(COUNT)?.[1] ?? 0);
    if (this.peek() !== "{") throw new FormulaError("Unknown kind of definition");
    const body = this.readText();
    this.macros.define(name[1], count, kind === "DeclareMathOperator" ? `\\operatorname${star}{${body}}` : body);
  }

  /** Read a length, which can be in braces. Returns it relative to the font size. */
  private readLength(): number {
    if (this.source.startsWith("*", this.position)) this.position += 1;
    let match: RegExpExecArray | null;
    if (this.peek() === "{") {
      LENGTH.lastIndex = 0;
      match = LENGTH.exec(this.readText());
    } else {
      match = this.take(LENGTH);
    }
    if (!match) throw new FormulaError("A length is missing");
    const length = Math.min(Math.floor(parseFloat(match[2]) * UNITS[match[3]] * 1000 + 0.5) / 1000, 100);
    return match[1] === "-" ? -length : length;
  }

  /** Read something with a color for itself, its background or its border. */
  private readColors(name: string): MathNode {
    if (name === "bbox") {
      const colors = (this.take(OPTION)?.[1] ?? "").split(",").map((part) => this.parseColor(part.trim()));
      const color = colors.filter(Boolean).at(-1);
      const content = this.readArgument(this.isBlock);
      return color ? element("mstyle", [content], { mathbackground: `#${color}` }) : content;
    }
    const color = this.parseColor(this.readText());
    if (name === "color" || name === "textcolor") {
      const content = this.readArgument(this.isBlock);
      return color ? element("mstyle", [content], { mathcolor: `#${color}` }) : content;
    }
    const background = name === "fcolorbox" ? this.parseColor(this.readText()) : color;
    let content = this.readWords("");
    if (background) content = element("mstyle", [content], { mathbackground: `#${background}` });
    if (name === "colorbox") return content;
    return element("menclose", [content], { notation: "box", ...(color ? { mathcolor: `#${color}` } : {}) });
  }

  /** Read text, in which parts between $ are formulas again. */
  private readWords(alphabet: string): MathNode {
    const nodes: MathNode[] = [];
    for (const [index, part] of this.readText().split("$").entries()) {
      if (index % 2) {
        nodes.push(this.parse(part));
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

  /** Read the format of the columns of an array. Returns attributes, and where lines are around it. */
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
    const edges = lines.has(0) ? ["left"] : [];
    if (sides.length && lines.has(sides.length)) edges.push("right");
    return [attributes, edges];
  }

  private readEnvironment(): MathNode {
    const readName = () => this.readText().replace(/\*+$/, "");
    const name = readName();
    const matrix = lookup(DATA.matrices, name);
    const cases = lookup(CASES, name);
    const isAligned = ALIGNED.includes(name);
    const isCentered = CENTERED.includes(name);
    let attributes: Record<string, string> = {};
    let edges: string[] = [];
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
    const lines = new Map<number, string>();
    for (let end = ""; end !== "\\end";) {
      while (!rows.at(-1)!.length && lookup(LINES, this.peek())) {
        lines.set(rows.length - 1, LINES[this.next()]);
      }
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
    const inner = rows.slice(1).map((_, index) => lines.get(index + 1) ?? "none");
    if (inner.some((line) => line !== "none")) attributes.rowlines = inner.join(" ");
    if (lines.has(0)) edges.push("top");
    if (lines.has(rows.length)) edges.push("bottom");
    let content = table(rows, attributes);
    if (edges.length) content = element("menclose", [content], { notation: edges.join(" ") });
    if (cases) return fence(cases[0], [content], cases[1]);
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
