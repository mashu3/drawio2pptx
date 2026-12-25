/** Calculates the sizes in shapes.json, such as "min(w, h)/2". */
type Functions = Record<string, (...values: number[]) => number>;

const TOKENS = /\d*\.?\d+|[A-Za-z_]\w*|[<>]=?|==|[-+*/(),]/g;

export const FUNCTIONS: Functions = {
  min: Math.min,
  max: Math.max,
  abs: Math.abs,
  sin: Math.sin,
  cos: Math.cos,
  tan: Math.tan,
  sqrt: (x) => Math.sqrt(Math.max(x, 0)),
  floor: Math.floor,
  round: (x) => Math.floor(x + 0.5),
  if: (condition, yes, no) => (condition ? yes : no),
  clamp: (value, most) => Math.max(0, Math.min(most, value)), // A size that has to fit
};
const COMPARISONS: Record<string, (a: number, b: number) => boolean> = {
  "<": (a, b) => a < b, ">": (a, b) => a > b, "<=": (a, b) => a <= b, ">=": (a, b) => a >= b, "==": (a, b) => a === b,
};

/** Return the value of an expression. Dividing by zero gives zero. */
export function calculate(text: string, names: Record<string, number>, functions: Functions = FUNCTIONS): number {
  const tokens = (text.match(TOKENS) ?? []).reverse();
  const peek = () => tokens.at(-1) ?? "";

  function comparison(): number {
    const value = sum();
    return peek() in COMPARISONS ? Number(COMPARISONS[tokens.pop()!](value, sum())) : value;
  }

  function sum(): number {
    let value = product();
    while (peek() === "+" || peek() === "-") value += tokens.pop() === "+" ? product() : -product();
    return value;
  }

  function product(): number {
    let value = atom();
    while (peek() === "*" || peek() === "/") {
      if (tokens.pop() === "*") {
        value *= atom();
      } else {
        const divisor = atom();
        value = divisor ? value / divisor : 0;
      }
    }
    return value;
  }

  function atom(): number {
    const token = tokens.pop() ?? "";
    if (token === "-") return -atom();
    if (token === "+") return atom();
    if (token === "(") {
      const value = comparison();
      tokens.pop();
      return value;
    }
    if (peek() === "(" && Object.hasOwn(functions, token)) {
      const values: number[] = [];
      while (tokens.pop() !== ")") values.push(comparison()); // Skips the opening bracket and commas
      return functions[token](...values);
    }
    if (Object.hasOwn(names, token)) return names[token];
    const value = Number(token);
    if (token === "" || Number.isNaN(value)) throw new Error(`Broken expression '${text}'`);
    return value;
  }

  return comparison();
}
