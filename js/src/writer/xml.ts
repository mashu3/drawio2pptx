/** Builds XML, and the parts of DrawingML that shapes and connectors have in common. */
import { lineWidthToEmu } from "../geom/units";
import { round } from "../numbers";

const NAMESPACES = {
  "xmlns:a": "http://schemas.openxmlformats.org/drawingml/2006/main",
  "xmlns:p": "http://schemas.openxmlformats.org/presentationml/2006/main",
  "xmlns:r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
};

export interface XmlNode {
  name: string;
  attributes: Record<string, string | number | null>;
  children: (XmlNode | string)[];
}

/** Create an element. Attributes and children that are null are left out. */
export function el(
  name: string, attributes: XmlNode["attributes"] = {}, ...children: (XmlNode | string | null)[]
): XmlNode {
  return { name, attributes, children: children.filter((child) => child !== null) };
}

/** Return an element and all elements inside of it. */
export function descendants(node: XmlNode): XmlNode[] {
  return [node, ...node.children.flatMap((child) => (typeof child === "string" ? [] : descendants(child)))];
}

/** Escape text. Characters that XML does not allow are left out. */
function escape(text: string): string {
  return text
    .replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]/g, "")
    .replaceAll("&", "&amp;").replaceAll("<", "&lt;").replaceAll(">", "&gt;").replaceAll('"', "&quot;")
    .replace(/[\t\n\r]/g, (char) => `&#${char.charCodeAt(0)};`);
}

function toText({ name, attributes, children }: XmlNode): string {
  const values = Object.entries(attributes).filter(([, value]) => value !== null);
  const start = [name, ...values.map(([key, value]) => `${key}="${escape(String(value))}"`)].join(" ");
  const content = children.map((child) => (typeof child === "string" ? escape(child) : toText(child))).join("");
  return content ? `<${start}>${content}</${name}>` : `<${start}/>`;
}

/** Write the root element of a file. */
export function serialize(root: XmlNode): string {
  const attributes = root.name.includes(":") ? { ...NAMESPACES, ...root.attributes } : root.attributes;
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n${toText({ ...root, attributes })}`;
}

export function colorNode(color: string, opacity = 1): XmlNode {
  const alpha = opacity < 1 ? el("a:alpha", { val: round(Math.max(opacity, 0) * 100000) }) : null;
  return el("a:srgbClr", { val: color }, alpha);
}

/** A fill of one color, or an explicit "no fill" for null. */
export function fillNode(color: string | null, opacity = 1): XmlNode {
  return color === null ? el("a:noFill") : el("a:solidFill", {}, colorNode(color, opacity));
}

/** A line. Its width is in px. */
export function lineNode(
  color: string | null, width: number, opacity = 1, dash: string | null = null, ends: XmlNode[] = [],
): XmlNode {
  return el(
    "a:ln", { w: color !== null && width > 0 ? lineWidthToEmu(width) : null }, fillNode(color, opacity),
    color !== null && dash && dash !== "solid" ? el("a:prstDash", { val: dash }) : null, ...ends,
  );
}

/** Shapes have the shadow of the theme unless they have an empty list of effects. */
export function shadowNode(hasShadow: boolean): XmlNode | null {
  return hasShadow ? null : el("a:effectLst");
}
