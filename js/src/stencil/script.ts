/**
 * Runs the small part of JavaScript that the shapes of draw.io are written in.
 *
 * Scripts only see the values that they are given, never those of the page, and have to end within a number of
 * steps. That is why they are not run by the browser itself, which would also be refused by many pages. The
 * bodies of functions are read when they are called, so syntax that is not known here only affects one function.
 */
export type Value = null | boolean | number | string | Value[] | ScriptObject;
type Run = (self: Value, args: Value[]) => Value | void;

/** A script that cannot be read or run. */
export class ScriptError extends Error {}

/** An object of a script, with what it inherits from. */
export class ScriptObject {
  readonly values: Map<string, Value>;

  constructor(values: Record<string, Value> | Map<string, Value> = {}, readonly parent: ScriptObject | null = null) {
    this.values = new Map(values instanceof Map ? values : Object.entries(values));
  }

  get(key: string): Value {
    return this.values.get(key) ?? this.parent?.get(key) ?? null;
  }
}

/** A function, which gets "this" and its arguments. */
export class ScriptFunction extends ScriptObject {
  constructor(readonly run: Run) {
    super({ prototype: new ScriptObject() });
  }
}

/** A function that does not need "this". Missing arguments are undefined. */
export function native(run: (...args: Value[]) => Value | void): ScriptFunction {
  return new ScriptFunction((_, args) => run(...args));
}

const TOKEN = new RegExp([
  /(\s+|\/\/[^\n]*|\/\*[^]*?\*\/)/, /(0[xX][\da-fA-F]+|(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?)/, /([A-Za-z_$][\w$]*)/,
  /("(?:[^"\\\n]|\\[^])*"|'(?:[^'\\\n]|\\[^])*')/,
  /(=>|>>>|<<|>>|[=!]==?|[<>]=|&&|\|\||\+\+|--|[-+*/%&|^]=|[-+*/%&|^!~<>=?:;,.(){}[\]])/,
].map(({ source }) => source).join("|"), "y");
const ESCAPES: Record<string, string> = {
  n: "\n", t: "\t", r: "\r", b: "\b", f: "\f", v: "\v", 0: "\0", "\n": "",
};
const CLOSING = new Map([["(", ")"], ["[", "]"], ["{", "}"]]);
const PRECEDENCE = new Map(Object.entries({
  "||": 1, "&&": 2, "|": 3, "^": 4, "&": 5, "==": 6, "!=": 6, "===": 6, "!==": 6, "<": 7, ">": 7, "<=": 7, ">=": 7,
  "<<": 8, ">>": 8, ">>>": 8, "+": 9, "-": 9, "*": 10, "/": 10, "%": 10,
}));
const ASSIGNMENTS = ["=", "+=", "-=", "*=", "/=", "%=", "&=", "|=", "^="];
const MAX_STEPS = 200_000;
const MAX_LENGTH = 100_000;

export function toNumber(value: Value | undefined): number {
  if (typeof value === "string") return Number(value.trim());
  return value === null || value === undefined || typeof value !== "object" ? Number(value ?? 0) : NaN;
}

export function toText(value: Value | undefined): string {
  if (Array.isArray(value)) return join(value);
  return value instanceof ScriptObject ? "[object Object]" : String(value ?? null);
}

/** Arrays may contain the same one many times, so the length is checked while the text grows. */
function join(items: Value[], separator: Value = ","): string {
  const between = toText(separator);
  let length = 0;
  return items.map((item) => {
    const text = item === null ? "" : toText(item);
    length += text.length + between.length;
    if (length > MAX_LENGTH) throw new ScriptError("text too long");
    return text;
  }).join(between);
}

function push(items: Value[], ...values: Value[]): number {
  if (items.length + values.length > MAX_LENGTH) throw new ScriptError("array too long");
  for (const value of values) items.push(value);
  return items.length;
}

export function isTrue(value: Value | undefined): boolean {
  return Boolean(value);
}

function isEqual(a: Value, b: Value): boolean {
  if (typeof a === typeof b || a === null || b === null) return a === b;
  const [left, right] = [a, b].map((value) => (typeof value === "object" ? toText(value) : value));
  return typeof left === "string" && typeof right === "string" ? left === right : toNumber(left) === toNumber(right);
}

function add(a: Value, b: Value): Value {
  const isText = (value: Value) => typeof value === "string" || (typeof value === "object" && value !== null);
  if (!isText(a) && !isText(b)) return toNumber(a) + toNumber(b);
  const text = toText(a) + toText(b);
  if (text.length > MAX_LENGTH) throw new ScriptError("text too long");
  return text;
}

type Operator = (a: Value, b: Value) => Value;

const compare = (run: (a: number | string, b: number | string) => boolean): Operator => (a, b) =>
  typeof a === "string" && typeof b === "string" ? run(a, b) : run(toNumber(a), toNumber(b));
const calculate = (run: (a: number, b: number) => number): Operator => (a, b) => run(toNumber(a), toNumber(b));

const OPERATORS = new Map<string, Operator>(Object.entries({
  "+": add, "-": calculate((a, b) => a - b), "*": calculate((a, b) => a * b), "/": calculate((a, b) => a / b),
  "%": calculate((a, b) => a % b),
  "===": (a: Value, b: Value) => a === b, "!==": (a: Value, b: Value) => a !== b,
  "==": isEqual, "!=": (a: Value, b: Value) => !isEqual(a, b),
  "<": compare((a, b) => a < b), ">": compare((a, b) => a > b),
  "<=": compare((a, b) => a <= b), ">=": compare((a, b) => a >= b),
  "&": calculate((a, b) => a & b), "|": calculate((a, b) => a | b), "^": calculate((a, b) => a ^ b),
  "<<": calculate((a, b) => a << b), ">>": calculate((a, b) => a >> b), ">>>": calculate((a, b) => a >>> b),
}));

// ---- members of text and arrays ----
const positionOf = (value: Value | undefined): number | undefined => (value == null ? undefined : toNumber(value));

const TEXT_METHODS = new Map<string, (text: string, ...args: Value[]) => Value>(Object.entries({
  charAt: (text: string, index?: Value) => text.charAt(toNumber(index)),
  charCodeAt: (text: string, index?: Value) => text.charCodeAt(toNumber(index)),
  substring: (text: string, start?: Value, end?: Value) => text.substring(toNumber(start), positionOf(end)),
  substr: (text: string, start?: Value, length?: Value) => {
    const rest = text.slice(toNumber(start));
    return length == null ? rest : rest.slice(0, Math.max(toNumber(length), 0));
  },
  slice: (text: string, start?: Value, end?: Value) => text.slice(positionOf(start), positionOf(end)),
  split: (text: string, separator?: Value) => (separator == null ? [text] : text.split(toText(separator))),
  toString: (text: string) => text, trim: (text: string) => text.trim(),
  toLowerCase: (text: string) => text.toLowerCase(), toUpperCase: (text: string) => text.toUpperCase(),
  indexOf: (text: string, part?: Value) => text.indexOf(toText(part)),
  startsWith: (text: string, part?: Value) => text.startsWith(toText(part)),
  endsWith: (text: string, part?: Value) => text.endsWith(toText(part)),
}));
const LIST_METHODS = new Map<string, (items: Value[], ...args: Value[]) => Value>(Object.entries({
  push,
  slice: (items: Value[], start?: Value, end?: Value) => items.slice(positionOf(start), positionOf(end)),
  indexOf: (items: Value[], item: Value = null) => items.indexOf(item),
  toString: (items: Value[]) => toText(items),
  pop: (items: Value[]) => items.pop() ?? null,
  concat: (items: Value[], ...others: Value[]) => {
    const result = [...items];
    for (const other of others) {
      for (const value of Array.isArray(other) ? other : [other]) push(result, value);
    }
    return result;
  },
  join,
}));

/** The index that a key stands for, or -1. */
function toIndex(key: Value): number {
  const number = key === null ? NaN : toNumber(key);
  return Number.isInteger(number) && number >= 0 ? number : -1;
}

export function call(callee: Value, self: Value, args: Value[]): Value {
  if (!(callee instanceof ScriptFunction)) throw new ScriptError("not a function");
  return callee.run(self, args) ?? null;
}

/** Create an object, as "new" does. */
export function construct(callee: Value, args: Value[]): Value {
  if (!(callee instanceof ScriptFunction)) throw new ScriptError("not a constructor");
  const prototype = callee.values.get("prototype");
  const result = new ScriptObject({}, prototype instanceof ScriptObject ? prototype : null);
  const returned = callee.run(result, args) ?? null;
  return typeof returned === "object" && returned !== null ? returned : result;
}

function getObjectMember(owner: ScriptObject, name: string): Value {
  const value = owner.get(name);
  if (value !== null) return value;
  if (owner instanceof ScriptFunction) {
    if (name === "call") return new ScriptFunction((_, [self = null, ...args]) => owner.run(self, args));
    if (name === "apply") {
      return new ScriptFunction((_, [self = null, args]) => owner.run(self, Array.isArray(args) ? [...args] : []));
    }
  }
  return name === "hasOwnProperty" ? native((key) => key !== undefined && owner.values.has(toText(key))) : null;
}

export function getMember(owner: Value, key: Value): Value {
  if (owner instanceof ScriptObject) return getObjectMember(owner, toText(key));
  if (typeof owner === "string" || Array.isArray(owner)) {
    if (key === "length") return owner.length;
    const run = typeof key !== "string" ? undefined
      : typeof owner === "string" ? TEXT_METHODS.get(key)?.bind(null, owner) : LIST_METHODS.get(key)?.bind(null, owner);
    return run ? native(run) : owner[toIndex(key)] ?? null;
  }
  if (owner === null) throw new ScriptError(`no value to read '${toText(key)}' from`);
  if (key === "toString") return native(() => toText(owner));
  return key === "toFixed" ? native((digits) => toNumber(owner).toFixed(Math.min(toNumber(digits), 20))) : null;
}

function setMember(owner: Value, key: Value, value: Value): void {
  if (owner instanceof ScriptObject) {
    owner.values.set(toText(key), value);
  } else if (Array.isArray(owner)) {
    const position = toIndex(key);
    if (position < 0 || position >= MAX_LENGTH) throw new ScriptError("not a position in an array");
    while (owner.length < position) owner.push(null);
    owner[position] = value;
  } else {
    throw new ScriptError(`no object to set '${toText(key)}' of`);
  }
}

// ---- scopes and what can be assigned to ----
/** The variables of a function, and of what is around it. */
class Scope {
  constructor(readonly values: Map<string, Value>, readonly parent: Scope | null, readonly self: Value = null) {}

  find(name: string): Scope | null {
    return this.values.has(name) ? this : this.parent?.find(name) ?? null;
  }
}

interface Expression {
  (scope: Scope): Value;
  /** Only for what can be assigned to. */
  set?: (scope: Scope, value: Value) => void;
  /** Only for members: the object and the member. */
  resolve?: (scope: Scope) => [owner: Value, member: Value];
}
/** How a statement left the code around it, or undefined. */
type Exit = { type: "break" | "continue" } | { type: "return"; value: Value };
type Statement = (scope: Scope) => Exit | undefined;

function nameExpression(name: string): Expression {
  const read: Expression = (scope) => {
    const owner = scope.find(name);
    if (!owner) throw new ScriptError(`unknown name '${name}'`);
    return owner.values.get(name)!;
  };
  read.set = (scope, value) => void (scope.find(name) ?? scope).values.set(name, value);
  return read;
}

function memberExpression(owner: Expression, key: Expression): Expression {
  const read: Expression = (scope) => getMember(owner(scope), key(scope));
  read.set = (scope, value) => setMember(owner(scope), key(scope), value);
  read.resolve = (scope) => {
    const self = owner(scope);
    return [self, getMember(self, key(scope))];
  };
  return read;
}

// ---- reading ----
interface Token {
  kind: "number" | "name" | "string" | "sign";
  value: string | number;
}

function tokenize(text: string): Token[] {
  const tokens: Token[] = [];
  TOKEN.lastIndex = 0;
  while (TOKEN.lastIndex < text.length) {
    const start = TOKEN.lastIndex;
    const match = TOKEN.exec(text);
    if (!match) throw new ScriptError(`cannot read '${text.slice(start, start + 20)}'`);
    const [, , number, name, literal, sign] = match;
    if (number !== undefined) tokens.push({ kind: "number", value: Number(number) });
    else if (name !== undefined) tokens.push({ kind: "name", value: name });
    else if (sign !== undefined) tokens.push({ kind: "sign", value: sign });
    else if (literal !== undefined) {
      const value = literal.slice(1, -1).replace(
        /\\(?:u([\da-fA-F]{4})|x([\da-fA-F]{2})|([^]))/g,
        (_, long?: string, short?: string, char?: string) =>
          long || short ? String.fromCharCode(parseInt((long || short)!, 16)) : ESCAPES[char!] ?? char!,
      );
      tokens.push({ kind: "string", value });
    }
  }
  return tokens;
}

/** The position of the closing bracket for each opening one. */
function matchBrackets(tokens: Token[]): Map<number, number> {
  const result = new Map<number, number>();
  const opened: number[] = [];
  for (const [index, { kind, value }] of tokens.entries()) {
    if (kind !== "sign") continue;
    if (CLOSING.has(value as string)) {
      opened.push(index);
    } else if (value === ")" || value === "]" || value === "}") {
      const opening = opened.pop();
      if (opening === undefined || CLOSING.get(tokens[opening].value as string) !== value) {
        throw new ScriptError("brackets do not match");
      }
      result.set(opening, index);
    }
  }
  if (opened.length) throw new ScriptError("brackets do not match");
  return result;
}

/** Runs scripts, which share their variables. */
export class Machine {
  readonly scope: Scope;
  private steps = 0;

  constructor(names: Record<string, Value>) {
    this.scope = new Scope(new Map(Object.entries(names)), null);
  }

  /** Allow the next part to use the full number of steps. */
  start(): void {
    this.steps = 0;
  }

  step(): void {
    if (++this.steps > MAX_STEPS) throw new ScriptError("too many steps");
  }

  /** Run a script. Statements that fail are skipped, so that the others still count. */
  run(text: string): void {
    const tokens = tokenize(text);
    const reader = new Reader(this, tokens, matchBrackets(tokens), 0, tokens.length);
    while (!reader.atEnd) {
      const start = reader.index;
      this.start();
      let statement: Statement;
      try {
        statement = reader.statement();
      } catch {
        reader.skipStatement(start);
        continue;
      }
      for (const name of reader.variables) if (!this.scope.values.has(name)) this.scope.values.set(name, null);
      try {
        statement(this.scope);
      } catch {
        // The other statements still count
      }
    }
  }
}

/** Turns tokens into functions that run them. */
class Reader {
  /** Functions, which can be called before they are defined. */
  private readonly definitions = new WeakSet<Statement>();

  constructor(
    private readonly machine: Machine, private readonly tokens: Token[], private readonly brackets: Map<number, number>,
    public index: number, private readonly end: number,
    /** The variables of the function, which exist from its start. */
    readonly variables = new Set<string>(),
  ) {}

  // ---- tokens ----
  get atEnd(): boolean {
    return this.index >= this.end;
  }

  /** Whether the next token is one of these signs or words. */
  private is(...signs: string[]): boolean {
    if (this.atEnd) return false;
    const { kind, value } = this.tokens[this.index];
    return (kind === "sign" || kind === "name") && signs.includes(value as string);
  }

  private accept(...signs: string[]): boolean {
    const isFound = this.is(...signs);
    if (isFound) this.index++;
    return isFound;
  }

  private expect(sign: string): void {
    if (this.accept(sign)) return;
    throw new ScriptError(`expected '${sign}' instead of '${this.atEnd ? "the end" : this.tokens[this.index].value}'`);
  }

  private next(): Token {
    if (this.atEnd) throw new ScriptError("the script ends too early");
    return this.tokens[this.index++];
  }

  private name(): string {
    const { kind, value } = this.next();
    if (kind !== "name") throw new ScriptError(`expected a name instead of '${value}'`);
    return value as string;
  }

  /** Go on after the statement that begins at this token. */
  skipStatement(start: number): void {
    this.index = start;
    const isBlock = ["function", "if", "for"].includes(String(this.tokens[start].value));
    while (!this.atEnd) {
      const { kind, value } = this.tokens[this.index];
      this.index = (this.brackets.get(this.index) ?? this.index) + 1;
      if (kind === "sign" && (value === ";" || (value === "{" && isBlock))) return;
    }
  }

  // ---- statements ----
  /** Read the rest of the tokens as statements. */
  block(): Statement {
    const statements: Statement[] = [];
    const definitions: Statement[] = [];
    while (!this.atEnd) {
      const statement = this.statement();
      (this.definitions.has(statement) ? definitions : statements).push(statement);
    }
    const all = [...definitions, ...statements];
    return (scope) => {
      for (const statement of all) {
        const exit = statement(scope);
        if (exit) return exit;
      }
      return undefined;
    };
  }

  /** A reader for what is between the next brackets. This one goes on after them. */
  private inner(): Reader {
    const opening = this.index;
    const closing = this.brackets.get(opening);
    if (closing === undefined) throw new ScriptError(`expected a bracket instead of '${this.next().value}'`);
    this.index = closing + 1;
    return new Reader(this.machine, this.tokens, this.brackets, opening + 1, closing, this.variables);
  }

  statement(): Statement {
    if (this.is("{")) return this.inner().block();
    if (this.accept(";")) return () => undefined;
    if (this.accept("function")) {
      const name = this.name();
      const create = this.function();
      const define: Statement = (scope) => void scope.values.set(name, create(scope));
      this.definitions.add(define);
      return define;
    }
    const { kind, value } = this.tokens[this.index];
    const read = kind === "name" ? Reader.statements.get(value as string) : undefined;
    if (read) {
      this.index++;
      return read(this);
    }
    const expression = this.expression();
    this.accept(";");
    return (scope) => void expression(scope);
  }

  private static readonly statements = new Map<string, (reader: Reader) => Statement>([
    ["var", (reader) => reader.declaration()], ["let", (reader) => reader.declaration()],
    ["const", (reader) => reader.declaration()], ["if", (reader) => reader.condition()],
    ["for", (reader) => reader.forLoop()], ["while", (reader) => reader.whileLoop()],
    ["do", (reader) => reader.doLoop()], ["switch", (reader) => reader.switch()], ["try", (reader) => reader.try()],
    ["throw", (reader) => reader.throw()], ["return", (reader) => reader.return()],
    ["break", (reader) => reader.exit("break")], ["continue", (reader) => reader.exit("continue")],
  ]);

  private throw(): Statement {
    const value = this.expression();
    this.accept(";");
    return (scope) => {
      throw new ScriptError(toText(value(scope)));
    };
  }

  private return(): Statement {
    const value = this.atEnd || this.is(";") ? null : this.expression();
    this.accept(";");
    return (scope) => ({ type: "return", value: value ? value(scope) : null });
  }

  private exit(type: "break" | "continue"): Statement {
    this.accept(";");
    return () => ({ type });
  }

  private declaration(): Statement {
    const declared: [name: string, value: Expression | null][] = [];
    do {
      const name = this.name();
      this.variables.add(name);
      declared.push([name, this.accept("=") ? this.assignment() : null]);
    } while (this.accept(","));
    this.accept(";");
    return (scope) => {
      for (const [name, value] of declared) if (value) scope.values.set(name, value(scope));
      return undefined;
    };
  }

  private condition(): Statement {
    const condition = this.inner().expression();
    const then = this.statement();
    const other = this.accept("else") ? this.statement() : null;
    return (scope) => (isTrue(condition(scope)) ? then(scope) : other?.(scope));
  }

  /** A loop. "isFirst" says that the body runs before the condition. */
  private loop(condition: Expression | null, body: Statement, update: Expression | null, isFirst = false): Statement {
    return (scope) => {
      let skip = isFirst;
      while (skip || !condition || isTrue(condition(scope))) {
        skip = false;
        this.machine.step();
        const exit = body(scope);
        if (exit?.type === "break") break;
        if (exit?.type === "return") return exit;
        update?.(scope);
      }
      return undefined;
    };
  }

  private forLoop(): Statement {
    const head = this.inner();
    const begin = head.index;
    if (head.accept("var", "let", "const") && !head.atEnd) this.variables.add(String(this.tokens[head.index].value));
    const next = head.index + 1 < head.end ? this.tokens[head.index + 1] : null;
    if (next?.kind === "name" && (next.value === "in" || next.value === "of")) return this.forEach(head);
    head.index = begin;
    const first: Statement = head.statement();
    const condition = head.is(";") ? null : head.expression();
    head.expect(";");
    const update = head.atEnd ? null : head.expression();
    const loop = this.loop(condition, this.statement(), update);
    return (scope) => {
      first(scope);
      return loop(scope);
    };
  }

  private forEach(head: Reader): Statement {
    const name = head.name();
    const takesKeys = head.name() === "in";
    const source = head.expression();
    const body = this.statement();
    const getItems = (value: Value): Value[] => {
      if (takesKeys) {
        return Array.isArray(value) ? value.map((_, index) => String(index))
          : value instanceof ScriptObject ? [...value.values.keys()] : [];
      }
      if (value instanceof ScriptObject) throw new ScriptError("not a list");
      return Array.isArray(value) || typeof value === "string" ? [...value] : [];
    };
    return (scope) => {
      for (const item of getItems(source(scope))) {
        this.machine.step();
        scope.values.set(name, item);
        const exit = body(scope);
        if (exit?.type === "break") break;
        if (exit?.type === "return") return exit;
      }
      return undefined;
    };
  }

  private whileLoop(): Statement {
    const condition = this.inner().expression();
    return this.loop(condition, this.statement(), null);
  }

  private doLoop(): Statement {
    const body = this.statement();
    this.expect("while");
    const condition = this.inner().expression();
    this.accept(";");
    return this.loop(condition, body, null, true);
  }

  private switch(): Statement {
    const subject = this.inner().expression();
    const inner = this.inner();
    const cases: { test: Expression | null; statements: Statement[] }[] = [];
    while (!inner.atEnd) {
      const isDefault = inner.accept("default");
      if (!isDefault) inner.expect("case");
      const test = isDefault ? null : inner.expression();
      inner.expect(":");
      const statements: Statement[] = [];
      while (!inner.atEnd && !inner.is("case", "default")) statements.push(inner.statement());
      cases.push({ test, statements });
    }
    return (scope) => {
      const value = subject(scope);
      let start = cases.findIndex(({ test }) => test && value === test(scope));
      if (start < 0) start = cases.findIndex(({ test }) => !test);
      if (start < 0) return undefined;
      for (const statement of cases.slice(start).flatMap(({ statements }) => statements)) {
        const exit = statement(scope);
        if (exit) return exit.type === "break" ? undefined : exit;
      }
      return undefined;
    };
  }

  private try(): Statement {
    const body = this.inner().block();
    let name: string | null = null;
    let handler: Statement | null = null;
    if (this.accept("catch")) {
      if (this.is("(")) name = this.inner().name();
      handler = this.inner().block();
    }
    const final = this.accept("finally") ? this.inner().block() : null;
    return (scope) => {
      let exit: Exit | undefined;
      try {
        exit = body(scope);
      } catch (error) {
        if (!(error instanceof ScriptError)) throw error;
        if (name) scope.values.set(name, new ScriptObject({ message: error.message }));
        exit = handler?.(scope);
      }
      return final?.(scope) ?? exit;
    };
  }

  // ---- expressions ----
  expression(): Expression {
    const parts = [this.assignment()];
    while (this.accept(",")) parts.push(this.assignment());
    if (parts.length === 1) return parts[0];
    return (scope) => {
      let value: Value = null;
      for (const part of parts) value = part(scope);
      return value;
    };
  }

  private assignment(): Expression {
    if (this.isArrow()) return this.arrow();
    const target = this.choice();
    if (!this.is(...ASSIGNMENTS)) return target;
    const operator = OPERATORS.get(String(this.next().value).slice(0, -1));
    const { set } = target;
    if (!set) throw new ScriptError("cannot assign to this");
    const value = this.assignment();
    return (scope) => {
      const result = operator ? operator(target(scope), value(scope)) : value(scope);
      set(scope, result);
      return result;
    };
  }

  private choice(): Expression {
    const condition = this.binary(1);
    if (!this.accept("?")) return condition;
    const then = this.assignment();
    this.expect(":");
    const other = this.assignment();
    return (scope) => (isTrue(condition(scope)) ? then(scope) : other(scope));
  }

  private binary(lowest: number): Expression {
    let left = this.unary();
    while (!this.atEnd) {
      const { kind, value: sign } = this.tokens[this.index];
      const precedence = kind === "sign" ? PRECEDENCE.get(sign as string) : undefined;
      if (!precedence || precedence < lowest) break;
      this.index++;
      left = combine(sign as string, left, this.binary(precedence + 1));
    }
    return left;
  }

  private unary(): Expression {
    if (this.is("++", "--")) return change(this.next().value === "++" ? 1 : -1, this.unary(), true);
    if (this.is("-", "+", "!", "~", "typeof", "void")) {
      const sign = this.next().value;
      const value = this.unary();
      switch (sign) {
        case "-": return (scope) => -toNumber(value(scope));
        case "+": return (scope) => toNumber(value(scope));
        case "!": return (scope) => !isTrue(value(scope));
        case "~": return (scope) => ~toNumber(value(scope));
        case "typeof": return (scope) => typeOf(value(scope));
        default: return () => null;
      }
    }
    const value = this.postfix();
    return this.is("++", "--") ? change(this.next().value === "++" ? 1 : -1, value, false) : value;
  }

  private postfix(): Expression {
    let value = this.accept("new") ? this.new() : this.primary();
    for (;;) {
      if (this.is(".", "[")) value = this.member(value);
      else if (this.is("(")) value = this.call(value, this.arguments());
      else return value;
    }
  }

  private member(owner: Expression): Expression {
    if (!this.accept(".")) return memberExpression(owner, this.inner().expression());
    const key = this.name();
    return memberExpression(owner, () => key);
  }

  private arguments(): Expression[] {
    const inner = this.inner();
    const result: Expression[] = [];
    while (!inner.atEnd) {
      result.push(inner.assignment());
      if (!inner.atEnd) inner.expect(",");
    }
    return result;
  }

  private call(callee: Expression, args: Expression[]): Expression {
    return (scope) => {
      this.machine.step();
      const [self, run] = callee.resolve?.(scope) ?? [null, callee(scope)];
      return call(run, self, args.map((arg) => arg(scope)));
    };
  }

  private new(): Expression {
    let callee = this.primary();
    while (this.is(".", "[")) callee = this.member(callee);
    const args = this.is("(") ? this.arguments() : [];
    return (scope) => construct(callee(scope), args.map((arg) => arg(scope)));
  }

  private primary(): Expression {
    if (this.is("(")) return this.inner().expression();
    if (this.is("[")) {
      const items = this.arguments();
      return (scope) => items.map((item) => item(scope));
    }
    if (this.is("{")) return this.object();
    const { kind, value } = this.next();
    if (kind === "number" || kind === "string") return () => value;
    if (kind !== "name") throw new ScriptError(`unexpected '${value}'`);
    switch (value) {
      case "function":
        if (!this.is("(")) this.index++; // Its name
        return this.function();
      case "this": return (scope) => scope.self;
      case "null": case "undefined": return () => null;
      case "true": return () => true;
      case "false": return () => false;
      case "NaN": return () => NaN;
      case "Infinity": return () => Infinity;
      default: return nameExpression(value as string);
    }
  }

  private object(): Expression {
    const inner = this.inner();
    const members: [string, Expression][] = [];
    while (!inner.atEnd) {
      const { kind, value } = inner.next();
      if (kind === "sign") throw new ScriptError(`unexpected '${value}'`);
      const key = String(value);
      if (inner.is("(")) {
        members.push([key, inner.function()]);
      } else if (inner.atEnd || inner.is(",")) {
        members.push([key, nameExpression(key)]);
      } else {
        inner.expect(":");
        members.push([key, inner.assignment()]);
      }
      if (!inner.atEnd) inner.expect(",");
    }
    return (scope) => new ScriptObject(new Map(members.map(([key, value]) => [key, value(scope)])));
  }

  private isArrow(): boolean {
    if (this.atEnd) return false;
    const after = this.is("(") ? this.brackets.get(this.index)! + 1 : this.index + 1;
    return after < this.end && this.tokens[after].kind === "sign" && this.tokens[after].value === "=>";
  }

  private arrow(): Expression {
    const names = this.is("(") ? this.inner().parameters() : [this.name()];
    this.expect("=>");
    if (this.is("{")) return this.createFunction(names, this.inner(), true);
    const value = this.assignment();
    return this.createFunction(names, (scope) => ({ type: "return", value: value(scope) }), true);
  }

  private parameters(): string[] {
    const names: string[] = [];
    while (!this.atEnd) {
      names.push(this.name());
      if (!this.atEnd) this.expect(",");
    }
    return names;
  }

  /** Read the parameters and find the body of a function. */
  private function(): Expression {
    return this.createFunction(this.inner().parameters(), this.inner(), false);
  }

  private createFunction(names: string[], body: Reader | Statement, keepsThis: boolean): Expression {
    const variables = new Set<string>();
    let run = body instanceof Reader ? null : body;
    return (scope) => new ScriptFunction((self, args) => {
      if (body instanceof Reader) {
        run ??= new Reader(this.machine, body.tokens, body.brackets, body.index, body.end, variables).block();
      }
      this.machine.step();
      const values = new Map<string, Value>([...variables].map((name) => [name, null]));
      for (const [index, name] of names.entries()) values.set(name, args[index] ?? null);
      values.set("arguments", args);
      const exit = run!(new Scope(values, scope, keepsThis ? scope.self : self));
      return exit?.type === "return" ? exit.value : null;
    });
  }
}

function combine(sign: string, left: Expression, right: Expression): Expression {
  if (sign === "&&") return (scope) => {
    const value = left(scope);
    return isTrue(value) ? right(scope) : value;
  };
  if (sign === "||") return (scope) => {
    const value = left(scope);
    return isTrue(value) ? value : right(scope);
  };
  const operator = OPERATORS.get(sign)!;
  return (scope) => operator(left(scope), right(scope));
}

function change(difference: number, target: Expression, returnsNew: boolean): Expression {
  const { set } = target;
  if (!set) throw new ScriptError("cannot change this");
  return (scope) => {
    const old = toNumber(target(scope));
    set(scope, old + difference);
    return returnsNew ? old + difference : old;
  };
}

function typeOf(value: Value): string {
  if (value === null) return "undefined";
  return value instanceof ScriptFunction ? "function" : typeof value;
}
