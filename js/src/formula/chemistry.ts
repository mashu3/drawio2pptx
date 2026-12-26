/** Turns chemical equations, which are the argument of \ce, into LaTeX. */
import { lookup } from "../data/lookup";
import { FormulaError } from "./mathml";

/** Arrows, and what they are with something above or below. */
const ARROWS: Record<string, [plain: string, stretchy: string]> = {
  "<=>>": ["rightleftharpoons", "xrightleftharpoons"], "<<=>": ["rightleftharpoons", "xrightleftharpoons"],
  "<=>": ["rightleftharpoons", "xrightleftharpoons"], "<-->": ["rightleftarrows", "xtofrom"],
  "<->": ["longleftrightarrow", "xleftrightarrow"], "->": ["longrightarrow", "xrightarrow"],
  "<-": ["longleftarrow", "xleftarrow"],
};
const BONDS: Record<string, string> = {
  "-": "−", 1: "−", "=": "=", 2: "=", "#": "≡", 3: "≡", "~": "---", "...": "⋯", "....": "⋯",
};

const SPACE = /\s+/uy;
const MATH = /\$([^$]*)\$/uy;
const ARROW = /<=>>|<<=>|<=>|<-->|<->|->|<-/uy;
const COMMAND = /\\([A-Za-z]+|.)/suy;
const AMOUNT = /([0-9]+)\/([0-9]+)|[0-9]+(?:\.[0-9]+)?|(?!pH)[a-z](?=\s*[A-Z([])/uy;
const NUMBER = /[0-9]+/uy;
const LETTERS = /[A-Za-z]+/uy;
const STATE = /\([a-z]{1,3}(?=[),])/uy; // Such as (aq)
const CHARGE = /[+-](?=\s|$|[)\],;}]|\([a-z]{1,3}\))/uy;
const GAS_OR_SOLID = /[v^](?=\s|$)/uy;
const SCRIPT = /[0-9]+[+-]?|[+-][0-9]*|[.*][+-]?|[A-Za-z]/uy;
const SCRIPT_PART = /\$[^$]*\$|\\[A-Za-z]+|[A-Z]+[A-Za-z]*|[a-z]{2,}|\./gu;

/** The content of a script. Single small letters are variables. */
function script(content: string): string {
  if (/^\([a-z]{1,3}[),]/.test(content)) return chemistryToLatex(content);
  return content.replace(SCRIPT_PART, (part) => {
    if (part[0] === "$") return part.slice(1, -1);
    if (part === ".") return "\\bullet ";
    return part[0] === "\\" ? `${part} ` : `\\mathrm{${part}}`;
  });
}

const QUANTITY =
  /^\s*([+-]?[0-9]+(?:[.,][0-9]+)?)?(?:\s*([eE]|x\s*10\^)\{?([+-]?[0-9]+)\}?)?\s*(.*)$/su;
const UNIT = /([A-Za-zµΩÅ°%]+|\\[A-Za-z]+)\s*(?:\^?\{?([+-]?[0-9]+)\}?)?/uy;

/** Convert units with exponents, such as mol s^-1. */
function units(source: string): string {
  let result = "";
  for (let position = 0; position < source.length;) {
    UNIT.lastIndex = position;
    const unit = UNIT.exec(source);
    if (unit) {
      const [text, name, exponent] = unit;
      position += text.length;
      result += name[0] === "\\" ? `${name} ` : `\\mathrm{${name.replaceAll("%", "\\%")}}`;
      if (exponent) result += `^{${exponent}}`;
      continue;
    }
    const char = source[position];
    position += 1;
    if (char === "*") result += "\\cdot ";
    else if (/[\s.]/.test(char)) result += "\\,";
    else if ("/()".includes(char)) result += `\\text{${char}}`;
    else throw new FormulaError("Unknown unit");
  }
  return result;
}

/** Convert a number with a unit, such as 12 kJ//mol, to LaTeX. */
export function unitToLatex(source: string): string {
  const [, number, power, exponent, rest] = QUANTITY.exec(source)!;
  const parts = number ? [number.replace(",", "{,}")] : [];
  if (exponent) parts.push(`10^{${exponent}}`);
  const [unit, ...below] = rest.trim().split(/\s*\/\/\s*/);
  if (below.length > 1) throw new FormulaError("Too many fractions");
  const result = parts.join(/^e$/i.test(power ?? "") ? "\\cdot " : "\\times ");
  const latex = below.length ? `\\tfrac{${units(unit)}}{${units(below[0])}}` : units(unit);
  return result + (result && latex ? "\\," : "") + latex;
}

class ChemistryParser {
  private position = 0;
  /** Scripts have _ or ^ as their kind, all else an empty one. */
  private parts: { kind: string; content: string }[] = [];
  /** Something that can have scripts is right before this. */
  private hasBase = false;
  /** An amount can be here. */
  private isStart = true;
  private hasSpace = false;

  constructor(private source: string) {}

  read(): string {
    while (this.position < this.source.length) this.readPart();
    return this.parts.map(({ kind, content }) => (kind ? `${kind}{${content}}` : content)).join("");
  }

  private take(pattern: RegExp): RegExpExecArray | null {
    pattern.lastIndex = this.position;
    const match = pattern.exec(this.source);
    if (match) this.position += match[0].length;
    return match;
  }

  /** Read what is in brackets. */
  private readGroup(opening = "{", closing = "}"): string {
    const start = this.position + 1;
    for (let index = this.position, depth = 0; index < this.source.length; index++) {
      if (this.source[index] === opening) depth += 1;
      if (this.source[index] === closing) depth -= 1;
      if (!depth) {
        this.position = index + 1;
        return this.source.slice(start, index);
      }
    }
    throw new FormulaError("A bracket is missing");
  }

  private follows(char: string): boolean {
    return this.source.startsWith(char, this.position);
  }

  /** Add something. Spaces before it only count between two parts of the same side of an equation. */
  private add(content: string, hasBase = true, isStart = false): void {
    if (this.hasSpace && !this.isStart && !isStart) this.parts.push({ kind: "", content: "\\ " });
    this.parts.push({ kind: "", content });
    this.hasBase = hasBase;
    this.isStart = isStart;
    this.hasSpace = false;
  }

  private addScript(kind: string, content: string): void {
    const last = this.parts.at(-1);
    const previous = last && !this.hasSpace ? last.kind : "";
    if (previous === kind) {
      last!.content += content;
      return;
    }
    // Without a base, it belongs to what follows. Other scripts are one after the other, not one above the other
    if (!this.hasBase && !previous) this.add("{}", false);
    else if (previous && this.hasBase) this.parts.push({ kind: "", content: "{}" });
    this.parts.push({ kind, content });
  }

  private readPart(): void {
    if (this.take(SPACE)) {
      this.hasSpace = true;
      this.hasBase = false;
      return;
    }
    const math = this.take(MATH);
    if (math) return this.add(`{${math[1]}}`);
    const arrow = this.take(ARROW);
    if (arrow) return this.readArrow(...ARROWS[arrow[0]]);
    const command = this.take(COMMAND);
    if (command) return this.readCommand(command[1]);
    if (this.follows("{")) {
      const content = this.readGroup();
      return this.add(content.includes("\\") ? `{${content}}` : `\\text{${content}}`);
    }
    if (this.hasBase) {
      const number = this.take(NUMBER);
      if (number) return this.addScript("_", number[0]);
      const charge = this.take(CHARGE);
      if (charge) return this.addScript("^", charge[0]);
    } else {
      const mark = this.take(GAS_OR_SOLID);
      if (mark) return this.add(mark[0] === "^" ? "\\uparrow " : "\\downarrow ", false);
      const canHaveAmount = this.isStart || /[0-9]/.test(this.source[this.position]);
      const amount = canHaveAmount ? this.take(AMOUNT) : null;
      if (amount) {
        this.add(amount[1] === undefined ? amount[0] : `\\tfrac{${amount[1]}}{${amount[2]}}`);
        this.parts.push({ kind: "", content: "\\," });
        this.take(SPACE);
        this.hasBase = false;
        return;
      }
    }
    this.readSymbol();
  }

  private readArrow(plain: string, stretchy: string): void {
    const labels: string[] = [];
    while (labels.length < 2 && this.follows("[")) labels.push(chemistryToLatex(this.readGroup("[", "]")));
    const [above, below] = labels;
    const option = below === undefined ? "" : `[{${below}}]`;
    this.add(above === undefined ? `\\${plain} ` : `\\,\\${stretchy}${option}{${above}}\\,`, false, true);
  }

  private readCommand(name: string): void {
    if (name === "bond") {
      const bond = lookup(BONDS, this.follows("{") ? this.readGroup() : "");
      if (!bond) throw new FormulaError("Unknown bond");
      return this.add(`\\text{${bond}}`, false);
    }
    let latex = `\\${name}`;
    if (/^[A-Za-z]/.test(name) && !this.follows("{")) this.take(SPACE);
    while (this.follows("{")) {
      const content = this.readGroup();
      latex += `{${name === "frac" ? chemistryToLatex(content) : content}}`;
    }
    this.add(`${latex} `);
  }

  private readSymbol(): void {
    const state = this.take(STATE);
    if (state) {
      this.hasSpace = false;
      return this.add(`\\,(\\mathrm{${state[0].slice(1)}}`);
    }
    const letters = this.take(LETTERS);
    if (letters) return this.add(`\\mathrm{${letters[0]}}`);
    const char = String.fromCodePoint(this.source.codePointAt(this.position)!);
    this.position += char.length;
    if (char === "_" || char === "^") {
      const content = this.follows("{")
        ? this.readGroup() : (this.take(SCRIPT) ?? this.take(COMMAND) ?? this.take(MATH))?.[0];
      if (content === undefined) throw new FormulaError("A script is missing");
      return this.addScript(char, script(content));
    }
    if ((char === "." || char === "*") && this.source.slice(this.position).trim()) {
      this.hasSpace = false;
      return this.add("\\cdot ", false, true);
    }
    if ("-=#".includes(char) && this.hasBase) return this.add(`\\text{${BONDS[char]}}`, false);
    if ("+-=".includes(char)) return this.add(char, false, true);
    if ("}&%#".includes(char)) throw new FormulaError(`Misplaced ${char}`);
    this.add(char, char === ")" || char === "]");
  }
}

/** Convert a chemical equation, such as 2H2 + O2 -> 2H2O, to LaTeX. */
export function chemistryToLatex(source: string): string {
  return new ChemistryParser(source).read();
}
