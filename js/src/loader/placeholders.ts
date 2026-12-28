/** Fills in placeholders such as %name% in the labels and tooltips of shapes with custom data. */
import { attribute, findAll, findChildren } from "../dom";
import { parseGeometry } from "./geometry";

const OBJECT_TAGS = ["UserObject", "object"];
const PLACEHOLDER = /%(date\{[^{}\n\r\u2028\u2029]*\}|[^%{}"'=;]+)%/g;
const PAGE_COUNTER = /^(pagecount|pagenumber)\s*([+-])\s*([0-9]{1,9})$/;
const DATE_PART = /d{1,4}|m{1,4}|yy(?:yy)?|HH?|hh?|MM?|ss?|TT?|tt?|"[^"]*"|'[^']*'/g;

/** Format a date like draw.io, for example yyyy-mm-dd or dddd, mmmm d, yyyy. */
function formatDate(now: Date, pattern: string): string {
  const two = (value: number) => String(value).padStart(2, "0");
  const name = (part: Intl.DateTimeFormatOptions) => now.toLocaleDateString("en", part);
  const hour = now.getHours() % 12 || 12;
  const half = now.getHours() < 12 ? "am" : "pm";
  const parts: Record<string, string | number> = {
    d: now.getDate(), dd: two(now.getDate()), ddd: name({ weekday: "short" }), dddd: name({ weekday: "long" }),
    m: now.getMonth() + 1, mm: two(now.getMonth() + 1), mmm: name({ month: "short" }), mmmm: name({ month: "long" }),
    yy: two(now.getFullYear() % 100), yyyy: now.getFullYear(), H: now.getHours(), HH: two(now.getHours()),
    h: hour, hh: two(hour), M: now.getMinutes(), MM: two(now.getMinutes()), s: now.getSeconds(), ss: two(now.getSeconds()),
    t: half[0], tt: half, T: half[0].toUpperCase(), TT: half.toUpperCase(),
  };
  return pattern.replace(DATE_PART, (part) => String(parts[part] ?? part.slice(1, -1)));
}

/** The value of a name that does not depend on the shape. */
function getVariable(name: string, variables: Map<string, string>): string | null {
  const [, counter, sign, step] = PAGE_COUNTER.exec(name) ?? [];
  if (counter && variables.has(counter)) return String(Number(variables.get(counter)) + Number(sign + step));
  const now = new Date();
  if (name.startsWith("date{")) return formatDate(now, name.slice(5, -1));
  if (name === "date") return now.toLocaleDateString();
  if (name === "time") return now.toLocaleTimeString();
  if (name === "timestamp") return now.toLocaleString();
  return variables.get(name) ?? null;
}

/**
 * Replace the placeholders of all shapes that have them turned on.
 *
 * A name is looked up in the data of the shape, then in that of its parents, and then in the variables.
 */
export function fillInPlaceholders(page: Element, variables: Map<string, string>): void {
  const cells = new Map(findAll(page, "mxCell").map((cell) => [cell.getAttribute("id"), cell]));

  const lookUp = (cell: Element, name: string): string | null => {
    if (name === "id") return cell.getAttribute("id");
    if ((name === "width" || name === "height") && attribute(cell, "vertex") === "1") {
      const geometry = parseGeometry(cell);
      return geometry && String(Math.round(geometry[name === "width" ? 2 : 3] * 100) / 100);
    }
    const seen = new Set<Element>();
    for (let current: Element | undefined = cell; current && !seen.has(current);) {
      seen.add(current);
      const data: Element | null = current.parentElement;
      if (data && OBJECT_TAGS.includes(data.tagName) && data.hasAttribute(name)) return data.getAttribute(name);
      current = cells.get(current.getAttribute("parent"));
    }
    return getVariable(name, variables);
  };

  for (const wrapper of OBJECT_TAGS.flatMap((tag) => findAll(page, tag))) {
    const cell = findChildren(wrapper, "mxCell")[0];
    if (!cell || attribute(wrapper, "placeholders") !== "1") continue;
    for (const key of ["value", "tooltip"]) {
      if (!attribute(cell, key)) continue;
      cell.setAttribute(key, attribute(cell, key).replace(PLACEHOLDER, (text, name: string, offset: number, all: string) => {
        if (name === "label" || name === "tooltip") return text;
        if (all[offset - 1] === "%") return text.slice(1); // %%name% stands for %name%
        return lookUp(cell, name) ?? text;
      }));
    }
  }
}
