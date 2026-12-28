/** Writes formulas as equations of Office. */
import { APPLY, element, readMath, symbol, type MathNode } from "../formula/mathml";
import { FONT_SCALE, measureNodes } from "../formula/size";
import { lookup } from "../data/lookup";
import { el, type XmlNode } from "./xml";

/** PowerPoint cannot open files with larger ones (hundredths of a point). */
const MAX_FONT_SIZE = 400000;
const NAMESPACES = {
  "xmlns:mc": "http://schemas.openxmlformats.org/markup-compatibility/2006",
  "xmlns:a14": "http://schemas.microsoft.com/office/drawing/2010/main",
  "xmlns:m": "http://schemas.openxmlformats.org/officeDocument/2006/math",
};

/** Operators that have what they apply to inside of them. */
const LARGE = "∑∏∐⋃⋂⋁⋀⨁⨂⨀⨄⨆∫∬∭⨌∮∯∰";
/** What they apply to ends at one of these. */
const LOOSE = "=≠<>≤≥≈≡∼≃≅∝→⇒⇔⟹⟺∈∉⊂⊆+−±∓,;:";
const OPENING = "([{⟨⌊⌈";
const CLOSING = ")]}⟩⌋⌉";

/** Marks above or below that become as wide as what they belong to. */
const WIDE_MARKS = "⏞⏟⎴⎵⏜⏝→←↔";

/** Size of characters above something. */
const SCRIPT = 0.73;
/** A character with its marks at the end of a text. */
const LAST_CHARACTER = /.[\u0300-\u036f\u20d0-\u20ff]*$/su;

/** Returns the ID of the relation to a link, or null if the link is not supported. */
type Relate = (link: string) => string | null;

/** Arrows in both directions. */
const PAIRS = "⇌⇄";

const STRIKES = [
  ["horizontalstrike", "strikeH"], ["verticalstrike", "strikeV"],
  ["updiagonalstrike", "strikeBLTR"], ["downdiagonalstrike", "strikeTLBR"],
];

/** Alphabets that are a style of the letters. All others have a value of their own. */
const STYLES: Record<string, string> = { normal: "p", bold: "b", "bold-italic": "bi" };

const LEAVES = ["mi", "mn", "mo", "mtext", "mspace"];
const NOTHING = "\u200b"; // Keeps PowerPoint from showing a box for something missing

/** Whether a list of characters has this one. */
function has(characters: string, char: string): boolean {
  return char.length === 1 && characters.includes(char);
}

function value(name: string, content: string | number): XmlNode {
  return el(name, { "m:val": content });
}

/** The alphabet of a symbol, "normal" if it is upright. */
function getVariant({ tag, text, attributes }: MathNode): string {
  return attributes.mathvariant ?? (tag === "mi" && Array.from(text).length === 1 ? "italic" : "normal");
}

/** A character that is about as wide (em). */
function space(width: number): string {
  const found = ([[0.2, "\u2009"], [0.24, "\u205f"], [0.4, "\u2005"], [0.8, "\u2002"], [1.5, "\u2003"]] as const)
    .find(([limit]) => width < limit);
  return found ? found[1] : "\u2003".repeat(Math.round(width));
}

/**
 * Join the cells of a line of a table. PowerPoint centers all columns of a real table, but it can align lines
 * at every other character &. Those in between only separate the columns.
 */
function align(cells: MathNode[][], sides: string[], hasGaps: boolean): MathNode[] {
  const mark = (text: string) => symbol("mo", text);
  return cells.flatMap((cell, index) => {
    // Without gaps, only pairs of columns have some space between them
    const gap = hasGaps ? "&\u2003" : sides[index] === "right" ? "&\u2003\u2003" : "&";
    const line = !hasGaps ? cell : sides[index] === "left" ? [mark("&"), ...cell] : [...cell, mark("&")];
    return index ? [mark(gap), ...line] : line;
  });
}

/** Whether something only has characters. Others cannot be moved up or down. */
function isText({ tag, children }: MathNode): boolean {
  return [...LEAVES, "mrow", "mstyle"].includes(tag) && children.every(isText);
}

/** Something invisible without a width, which is as high as the given nodes. */
function makeStrut(nodes: MathNode[]): MathNode {
  return element("mpadded", [element("mphantom", nodes)], { width: "0" });
}

/** Something with a line above or below. */
function makeMark(base: MathNode, mark: "‾" | "_"): MathNode {
  const parts = [base, symbol("mo", mark)];
  return mark === "‾" ? element("mover", parts, { accent: "true" }) : element("munder", parts, { accentunder: "true" });
}

type Part = [name: string, nodes: MathNode[]];

class FormulaWriter {
  private color: string | null = null;
  private background: string | null = null;

  private link: string | null = null;
  /** How far characters are moved up, relative to the font size. */
  private shift = 0;

  constructor(private runFormat: XmlNode, private relate: Relate) {}

  // ---- text ----
  /** The format of the characters. */
  private makeFormat(variant = "normal"): XmlNode {
    const { attributes, children } = this.runFormat;
    const recolor = (node: XmlNode): XmlNode => {
      const [color] = node.children as XmlNode[];
      return el(node.name, {}, el(color.name, { val: this.color }, ...color.children));
    };
    let format = (children as XmlNode[])
      .map((node) => (this.color && node.name === "a:solidFill" ? recolor(node) : node));
    if (this.background) {
      // As transparent as the characters
      const [color] = format.find(({ name }) => name === "a:solidFill")!.children as XmlNode[];
      const highlight = el("a:highlight", {}, el("a:srgbClr", { val: this.background }, ...color!.children));
      format = format.filter(({ name }) => name !== "a:highlight")
        .flatMap((node) => (node.name === "a:latin" ? [highlight, node] : [node]));
    }
    return {
      name: "a:rPr",
      attributes: { ...attributes, b: Number(variant.includes("bold")), i: Number(variant.includes("italic")) },
      children: format,
    };
  }

  /**
   * Write characters with an alphabet, as a part of the formula or as a text in it. They can have space after
   * each of them, relative to the font size, and a line below.
   */
  private writeText(text: string, variant = "normal", isFormula = true, spacing = 0, line = ""): XmlNode {
    const style = lookup(STYLES, variant);
    let properties: XmlNode | null = null;
    if (!isFormula) properties = el("m:rPr", {}, el("m:nor"));
    else if (style) properties = el("m:rPr", {}, value("m:sty", style));
    else if (variant !== "italic") properties = el("m:rPr", {}, value("m:scr", variant), value("m:sty", "p"));
    const format = this.makeFormat(variant);
    const size = Number(format.attributes.sz);
    if (spacing) format.attributes.spc = Math.floor(spacing * size + 0.5);
    if (line) format.attributes.u = line;
    if (this.shift) { // This also makes characters smaller, by a third
      format.attributes.sz = Math.floor(size * 1.5 + 0.5);
      format.attributes.baseline = Math.floor(this.shift / 1.5 * 100000 + 0.5);
    }
    if (this.link) format.children = [...format.children, el("a:hlinkClick", { "r:id": this.link })];
    return el("m:r", {}, properties, format, el("m:t", {}, text));
  }

  /** Write symbols and spaces, together if they have the same format. */
  private writeLeafGroup(nodes: MathNode[]): XmlNode[] {
    const groups: { variant: string; isFormula: boolean; text: string; spacing: number }[] = [];
    for (const node of nodes) {
      const width = node.tag === "mspace" ? parseFloat(node.attributes.width) : 0;
      if (width < 0) {
        const last = groups.pop(); // Only a character can have less space after it
        if (!last) continue;
        const start = last.text.search(LAST_CHARACTER);
        if (start) groups.push({ ...last, text: last.text.slice(0, start), spacing: 0 });
        groups.push({ ...last, text: last.text.slice(start), spacing: last.spacing + width });
        continue;
      }
      const [variant, isFormula] = [getVariant(node), node.tag !== "mtext"];
      const text = node.tag === "mspace" ? space(width) : node.text.replaceAll(APPLY, "");
      const last = groups.at(-1);
      if (last && last.variant === variant && last.isFormula === isFormula && !last.spacing) last.text += text;
      else if (text) groups.push({ variant, isFormula, text, spacing: 0 });
    }
    return groups.map(({ text, variant, isFormula, spacing }) => this.writeText(text, variant, isFormula, spacing));
  }

  // ---- rows ----
  writeRow(nodes: MathNode[]): XmlNode[] {
    const result: XmlNode[] = [];
    let leaves: MathNode[] = [];
    for (let position = 0; position < nodes.length;) {
      const node = nodes[position];
      position += 1;
      const isFunction = nodes[position]?.text === APPLY && position + 1 < nodes.length;
      if (LEAVES.includes(node.tag) && !isFunction && !has(LARGE, node.text)) {
        leaves.push(node);
        continue;
      }
      result.push(...this.writeLeafGroup(leaves));
      leaves = [];
      if (isFunction) {
        // The next one may be a function itself
        let end = position + 2;
        while (end + 1 < nodes.length && nodes[end].text === APPLY) end += 2;
        result.push(this.structure("func", [], ["fName", [node]], ["e", nodes.slice(position + 1, end)]));
        position = end;
      } else if (this.isLarge(node)) {
        const end = this.findOperand(nodes, position);
        result.push(this.writeLarge(node, nodes.slice(position, end)));
        position = end;
      } else {
        result.push(...this.writeNode(node));
      }
    }
    return [...result, ...this.writeLeafGroup(leaves)];
  }

  private isLarge(node: MathNode): boolean {
    const isBase = ["msub", "msup", "msubsup", "munder", "mover", "munderover"].includes(node.tag);
    const base = isBase ? node.children[0] : node;
    return base.tag === "mo" && has(LARGE, base.text);
  }

  /** Return where the part ends that a large operator applies to. */
  private findOperand(nodes: MathNode[], start: number): number {
    let depth = 0;
    for (let index = start; index < nodes.length; index++) {
      const text = nodes[index].tag === "mo" ? nodes[index].text : "";
      if (has(OPENING, text)) depth += 1;
      else if (has(CLOSING, text)) depth -= 1;
      if (depth < 0 || (depth === 0 && has(LOOSE, text) && index > start)) return index;
    }
    return nodes.length;
  }

  // ---- structures ----
  private writePart(nodes: MathNode[]): XmlNode[] {
    const content = this.writeRow(nodes);
    return content.length ? content : [this.writeText(NOTHING)];
  }

  /** The properties of an element, which also set the color of its lines. */
  private writeProperties(tag: string, properties: XmlNode[]): XmlNode {
    return el(`m:${tag}Pr`, {}, ...properties, el("m:ctrlPr", {}, this.makeFormat()));
  }

  /** Create an element with properties and named parts. */
  private structure(tag: string, properties: XmlNode[], ...parts: Part[]): XmlNode {
    return el(
      `m:${tag}`, {}, this.writeProperties(tag, properties),
      ...parts.map(([name, nodes]) => el(`m:${name}`, {}, ...this.writePart(nodes))),
    );
  }

  private writeLarge({ tag, text, children }: MathNode, operand: MathNode[]): XmlNode {
    const hasScripts = tag !== "mo";
    const lower = hasScripts && tag !== "msup" && tag !== "mover" ? [children[1]] : [];
    const upper = hasScripts && tag !== "msub" && tag !== "munder" ? [children[children.length - 1]] : [];
    const hasLimits = tag.startsWith("mu") || tag === "mover";
    return el(
      "m:nary", {},
      this.writeProperties("nary", [
        value("m:chr", hasScripts ? children[0].text : text), value("m:limLoc", hasLimits ? "undOvr" : "subSup"),
        value("m:subHide", lower.length ? 0 : 1), value("m:supHide", upper.length ? 0 : 1),
      ]),
      el("m:sub", {}, ...(lower.length ? this.writePart(lower) : [])),
      el("m:sup", {}, ...(upper.length ? this.writePart(upper) : [])),
      el("m:e", {}, ...this.writePart(operand)),
    );
  }

  /** Write one element of MathML. */
  private writeNode(node: MathNode): XmlNode[] {
    const { tag, attributes, children } = node;
    const [first, second, third] = children;
    if (LEAVES.includes(tag)) return this.writeLeafGroup([node]);
    switch (tag) {
      case "mrow":
        return first?.attributes.fence ? [this.writeFence(children)] : this.writeRow(children);
      case "mstyle": {
        const before = [this.color, this.background, this.link];
        this.color = attributes.mathcolor?.slice(1) ?? this.color;
        this.background = attributes.mathbackground?.slice(1) ?? this.background;
        if (attributes.href) this.link = this.relate(attributes.href);
        const result = this.writeRow(children);
        [this.color, this.background, this.link] = before;
        return result;
      }
      case "mfrac": {
        const kind = attributes.linethickness === "0" ? [value("m:type", "noBar")] : [];
        return [this.structure("f", kind, ["num", [first]], ["den", [second]])];
      }
      case "msqrt":
        return [el(
          "m:rad", {}, this.writeProperties("rad", [value("m:degHide", 1)]), el("m:deg"),
          el("m:e", {}, ...this.writePart([first])),
        )];
      case "mroot":
        return [this.structure("rad", [], ["deg", [second]], ["e", [first]])];
      case "msub":
        return [this.structure("sSub", [], ["e", [first]], ["sub", [second]])];
      case "msup":
        return [this.structure("sSup", [], ["e", [first]], ["sup", [second]])];
      case "msubsup":
        return [this.structure("sSubSup", [], ["e", [first]], ["sub", [second]], ["sup", [third]])];
      case "mtable":
        return this.writeTable(node);
      case "menclose":
        return [this.writeBox(node)];
      case "dashes": {
        // As wide as the given width. Above something, characters are smaller
        const count = Math.max(Math.floor(parseFloat(attributes.width) / SCRIPT * 4 + 0.5), 1);
        const spaces = "\u2003".repeat(Math.floor(count / 4)) + "\u2005".repeat(count % 4);
        return [this.writeText(spaces, "normal", true, 0, "dash")];
      }
      case "mpadded": {
        if (attributes.voffset) {
          const before = this.shift;
          if (children.every(isText)) this.shift += parseFloat(attributes.voffset);
          const result = this.writeRow(children);
          this.shift = before;
          return result;
        }
        const isHidden = children.length === 1 && first.tag === "mphantom";
        const sizes = [["width", "zeroWid"], ["height", "zeroAsc"], ["depth", "zeroDesc"]];
        const zeros = sizes.filter(([size]) => attributes[size]).map(([, name]) => value(`m:${name}`, 1));
        const properties = [value("m:show", isHidden ? 0 : 1), ...zeros];
        return [this.structure("phant", properties, ["e", isHidden ? first.children : children])];
      }
      case "mphantom":
        return [this.structure("phant", [value("m:show", 0)], ["e", children])];
    }
    return [this.writeLimits(node)];
  }

  private writeFence(children: MathNode[]): XmlNode {
    const separator = children.find(({ attributes }) => attributes.separator);
    const parts = children.slice(1, -1).filter(({ attributes }) => !attributes.separator);
    return this.structure("d", [
      value("m:begChr", children[0].text), ...(separator ? [value("m:sepChr", separator.text)] : []),
      value("m:endChr", children[children.length - 1].text),
    ], ...parts.map((part): Part => ["e", [part]]));
  }

  /** Write something with marks or other things above or below. */
  private writeLimits({ tag, attributes, children: [base, ...marks] }: MathNode): XmlNode {
    if (attributes.accent || attributes.accentunder) return this.writeMark(base, marks[0].text, tag === "mover");
    let lower = tag === "mover" ? null : marks[0];
    const upper = tag === "munder" ? null : marks[marks.length - 1];
    let result: XmlNode | null = null;
    if (base.attributes.stretchy && has(PAIRS, base.text)) return this.writePair(upper, lower);
    if (base.attributes.stretchy) {
      // An arrow that is as long as the text above it
      const gap = element("mspace", [], { width: "0.5em" });
      result = this.writeGroup([gap, upper ?? element("mrow"), gap], base.text, "bot", "bot");
    } else if (upper) {
      result = this.structure("limUpp", [], ["e", [base]], ["lim", [upper]]);
    }
    if (!lower) return result!;
    if (base.attributes.accentunder && has(WIDE_MARKS, base.children[1].text)) {
      // PowerPoint for Mac draws braces lower than it thinks, so an invisible line keeps the text below them
      const lines = [makeStrut([symbol("mo", "x")]), lower];
      lower = element("mtable", lines.map((line) => element("mtr", [element("mtd", [line])])));
    }
    return el(
      "m:limLow", {}, this.writeProperties("limLow", []),
      el("m:e", {}, ...(result ? [result] : this.writePart([base]))),
      el("m:lim", {}, ...this.writePart([lower])),
    );
  }

  /** Write arrows in both directions as two of them, since only single arrows become as long as their text. */
  private writePair(upper: MathNode | null, lower: MathNode | null): XmlNode {
    const labels = [upper, lower].map((label) => (label ? [label] : []));
    const [width, other] = labels.map((label) => measureNodes(label)[0]);
    const gap = element("mspace", [], { width: `${Math.max(other - width, 0) / 2 + 0.5}em` });
    const inner = this.writeGroup([gap, ...labels[0], gap], "→", "bot", "bot");
    const arrows = el(
      "m:groupChr", {},
      this.writeProperties("groupChr", [value("m:chr", "←"), value("m:pos", "bot"), value("m:vertJc", "bot")]),
      el("m:e", {}, inner),
    );
    if (!lower) return arrows;
    return el(
      "m:limLow", {}, this.writeProperties("limLow", []), el("m:e", {}, arrows),
      el("m:lim", {}, ...this.writePart(labels[1])),
    );
  }

  /** Write something with a wide character above ("top") or below ("bot"). One of them is on the line. */
  private writeGroup(nodes: MathNode[], char: string, position: string, line: string): XmlNode {
    return this.structure(
      "groupChr", [value("m:chr", char), value("m:pos", position), value("m:vertJc", line)], ["e", nodes],
    );
  }

  private writeMark(base: MathNode, mark: string, isAbove: boolean): XmlNode {
    const position = isAbove ? "top" : "bot";
    if (mark === "‾" || mark === "_") return this.structure("bar", [value("m:pos", position)], ["e", [base]]);
    if (has(WIDE_MARKS, mark)) return this.writeGroup([base], mark, position, isAbove ? "bot" : "top");
    return this.structure("acc", [value("m:chr", mark)], ["e", [base]]);
  }

  private writeBox({ attributes: { notation, mathcolor }, children }: MathNode): XmlNode {
    const names = notation.split(" ");
    const sides = [["top", "Top"], ["bottom", "Bot"], ["left", "Left"], ["right", "Right"]];
    const hidden = names.includes("box") ? [] : sides.filter(([side]) => !names.includes(side));
    const strikes = STRIKES.filter(([strike]) => names.includes(strike));
    const content = this.writePart(children);
    const before = this.color;
    this.color = mathcolor?.slice(1) ?? this.color;
    const properties = this.writeProperties(
      "borderBox", [...hidden.map(([, name]) => `hide${name}`), ...strikes.map(([, name]) => name)]
        .map((name) => value(`m:${name}`, 1)),
    );
    this.color = before;
    return el("m:borderBox", {}, properties, el("m:e", {}, ...content));
  }

  /**
   * Write a table with vertical lines as tables next to each other. In each of them, rows are as high as in all.
   */
  private writeTableWithLines(rows: MathNode[][][], sides: string[], lines: number[]): XmlNode {
    const gap = element("mspace", [], { width: "0.25em" });
    const ends = [...lines, sides.length];
    const parts = ends.map((end, part): Part => {
      const start = part ? ends[part - 1] : 0;
      const table = element("mtable", rows.map((cells) => {
        const line = Array.from({ length: end - start }, (_, index) => element("mtd", [...cells[start + index] ?? []]));
        line[line.length - 1].children.push(makeStrut([...cells.slice(0, start), ...cells.slice(end)].flat()));
        return element("mtr", line);
      }), { columnalign: sides.slice(start, end).join(" ") });
      return ["e", [gap, table, gap]];
    });
    return this.structure("d", [value("m:begChr", ""), value("m:sepChr", "|"), value("m:endChr", "")], ...parts);
  }

  /** Write a table. Its horizontal lines are drawn over it. */
  private writeTable(node: MathNode): XmlNode[] {
    const { rowlines, ...attributes } = node.attributes;
    if (!rowlines) return [this.writeColumns(node)];
    const lines = ["none", ...rowlines.split(" "), "none"];
    const size = { height: "0", depth: "0" };
    // Rows next to a line are higher, to have some space around it
    const struts = node.children.map((line, index) => {
      let height = element("mrow", line.children.flatMap((cell) => cell.children));
      if (lines[index] !== "none") height = makeMark(height, "‾");
      if (lines[index + 1] !== "none") height = makeMark(height, "_");
      return makeStrut([height]);
    });
    const plain = element("mtable", node.children.map((line, index) => {
      const last = line.children[line.children.length - 1];
      return element("mtr", [...line.children.slice(0, -1), element("mtd", [...last.children, struts[index]])]);
    }), attributes);
    const content = this.writeColumns(plain);
    const width = element("mpadded", [element("mphantom", [plain])], size);
    const rows = struts.map((strut, index) => {
      if (lines[index] === "none") return [strut];
      const base = element("mrow", [strut, width]);
      // Lines of texts can be dashed, but they are not as wide as something else
      const bar = lines[index] === "dashed"
        ? element("mover", [base, element("dashes", [], { width: String(measureNodes([plain])[0]) })])
        : makeMark(base, "‾");
      return [strut, element("mpadded", [bar], { width: "0", ...size })];
    });
    const overlay = content.name === "m:m" ? this.writeMatrix(rows.map((cell) => [cell]), 1)
      : this.structure("eqArr", [], ...rows.map((cell): Part => ["e", cell]));
    const properties = this.writeProperties("phant", [value("m:show", 1), value("m:zeroWid", 1)]);
    return [el("m:phant", {}, properties, el("m:e", {}, overlay)), content];
  }

  private writeColumns({ attributes, children }: MathNode): XmlNode {
    const rows = children.map((line) => line.children.map((cell) => cell.children));
    const count = Math.max(...rows.map((cells) => cells.length));
    const given = (attributes.columnalign || "center").split(" ");
    const sides = [...given, ...Array<string>(Math.max(count - given.length, 0)).fill(given[given.length - 1])];
    const lines = (attributes.columnlines ?? "").split(" ")
      .flatMap((line, index) => (line === "solid" && index + 1 < count ? [index + 1] : []));
    if (attributes.columnlines) return this.writeTableWithLines(rows, sides, lines);
    if (count === 1 && sides[0] === "center") {
      return this.structure("eqArr", [], ...rows.map(([cell]): Part => ["e", cell]));
    }
    if (!sides.includes("center") || attributes.columnspacing) {
      return this.structure(
        "eqArr", [], ...rows.map((cells): Part => ["e", align(cells, sides, !attributes.columnspacing)]),
      );
    }
    return this.writeMatrix(rows, count);
  }

  private writeMatrix(rows: MathNode[][][], count: number): XmlNode {
    const columns = el("m:mc", {}, el("m:mcPr", {}, value("m:count", count), value("m:mcJc", "center")));
    return el(
      "m:m", {}, this.writeProperties("m", [value("m:plcHide", 1), el("m:mcs", {}, columns)]),
      ...rows.map((cells) => el("m:mr", {}, ...Array.from(
        { length: count }, (_, index) => el("m:e", {}, ...this.writePart(cells[index] ?? [])),
      ))),
    );
  }
}

/**
 * Turn a run into a formula in MathML. Programs that cannot show it keep the run, which has its source.
 *
 * The formula gets the size and color of the run. "align" is for formulas with a line of their own.
 * "relate" creates relations to links. "margin" is space before the formula, relative to the font size.
 */
export function writeFormula(run: XmlNode, formula: string, align: string, relate: Relate, margin = 0): XmlNode {
  const [{ attributes: { lang, altLang, sz }, children }] = run.children as XmlNode[];
  const size = Math.min(Math.floor(Number(sz) * FONT_SCALE + 0.5), MAX_FONT_SIZE);
  const formats = ["a:solidFill", "a:effectLst", "a:highlight"];
  const kept = (children as XmlNode[]).filter(({ name }) => formats.includes(name));
  const format = el("a:rPr", { lang, altLang, sz: size }, ...kept, el("a:latin", { typeface: "Cambria Math" }));
  const math = readMath(formula);
  if (margin) math.children.unshift(element("mspace", [], { width: `${margin / FONT_SCALE}em` }));
  let content = el("m:oMath", {}, ...new FormulaWriter(format, relate).writeRow(math.children));
  if (math.attributes.display === "block") {
    const side = align === "left" || align === "right" ? align : "center";
    content = el("m:oMathPara", {}, el("m:oMathParaPr", {}, value("m:jc", side)), content);
  }
  return el(
    "mc:AlternateContent", NAMESPACES, el("mc:Choice", { Requires: "a14" }, el("a14:m", {}, content)),
    el("mc:Fallback", {}, run),
  );
}
