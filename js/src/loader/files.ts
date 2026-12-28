/** Finds the XML of draw.io in files: .drawio files, and images and pages that contain a copy of their diagram. */
import { attribute, parseXml } from "../dom";
import { decodeBase64 } from "../stencil/library";
import { MAX_INFLATED_BYTES } from "../streams";

const PNG_SIGNATURE = "\x89PNG\r\n\x1a\n";
const KEYWORDS = ["mxfile", "mxGraphModel"];
const EMPTY = "<mxfile/>";
const ENCODED_END = "%3C%2Fmxfile%3E";

/** Of all streams of a PDF file together. */
const MAX_STREAM_BYTES = 5 * MAX_INFLATED_BYTES;

/** Every byte as one character. */
function toBinary(data: Uint8Array): string {
  let text = "";
  for (let index = 0; index < data.length; index += 8192) {
    text += String.fromCharCode(...data.subarray(index, index + 8192));
  }
  return text;
}

const decodeUtf8 = (data: Uint8Array): string => new TextDecoder().decode(data);

/** Decompress data with or without the header of zlib. Anything after it is ignored. */
async function inflateAny(data: Uint8Array): Promise<Uint8Array | null> {
  for (const format of ["deflate", "deflate-raw"] as const) {
    const chunks: Uint8Array<ArrayBuffer>[] = [];
    const stream = new Blob([data as Uint8Array<ArrayBuffer>]).stream().pipeThrough(new DecompressionStream(format));
    const reader = stream.getReader();
    try {
      let size = 0;
      for (let part = await reader.read(); !part.done; part = await reader.read()) {
        size += part.value.length;
        if (size > MAX_INFLATED_BYTES) return null;
        chunks.push(part.value);
      }
    } catch {
      // Not compressed like this, or there is something after the end
    }
    if (chunks.length) return new Uint8Array(await new Blob(chunks).arrayBuffer());
  }
  return null;
}

/** Remove the percent-encoding, which some versions of draw.io have used twice. */
function decodePercent(text: string): string {
  try {
    for (let count = 0; count < 2 && text.startsWith("%"); count++) text = decodeURIComponent(text);
  } catch {
    // Not encoded, or broken. The XML parser decides
  }
  return text;
}

async function readPng(data: Uint8Array): Promise<string | null> {
  const view = new DataView(data.buffer, data.byteOffset, data.byteLength);
  let position = PNG_SIGNATURE.length;
  while (position + 8 <= data.length) {
    const size = view.getUint32(position);
    const kind = toBinary(data.subarray(position + 4, position + 8));
    const content = data.subarray(position + 8, position + 8 + size);
    position += size + 12;
    if (kind !== "tEXt" && kind !== "zTXt") continue;
    const end = content.indexOf(0);
    if (!KEYWORDS.includes(toBinary(content.subarray(0, end)))) continue;
    if (kind === "tEXt") return decodePercent(decodeUtf8(content.subarray(end + 1)));
    const text = await inflateAny(content.subarray(end + 2));
    return text && decodePercent(decodeUtf8(text).replaceAll("+", " "));
  }
  return null;
}

async function readPdf(data: Uint8Array): Promise<string | null> {
  // An attached file, or the subject of the document: as text, or as UTF-16 in hexadecimal digits
  const text = toBinary(data);
  const first = text.indexOf("%3Cmxfile");
  const last = first >= 0 ? text.indexOf(ENCODED_END, first) : -1;
  if (last >= 0) {
    return decodePercent(text.slice(first, last + ENCODED_END.length).replace(/\\([^\r\n])|\\?[\r\n]/g, "$1"));
  }
  const pattern = /(?<!end)stream\r?\n/g;
  let total = 0;
  for (let match = pattern.exec(text); match && total < MAX_STREAM_BYTES; match = pattern.exec(text)) {
    const start = match.index + match[0].length;
    const end = text.indexOf("endstream", start);
    if (end < 0) return null;
    pattern.lastIndex = end;
    const stream = await inflateAny(data.subarray(start, end));
    if (!stream) continue;
    total += stream.length;
    const head = toBinary(stream.subarray(0, 100)).trimStart();
    if (head.startsWith("<mxfile") || head.startsWith("<mxGraphModel")) return decodeUtf8(stream);
    const digits = /\/Subject\s*<FEFF([0-9A-Fa-f\s]+)>/.exec(toBinary(stream))?.[1].replace(/\s/g, "") ?? "";
    const subject = (digits.match(/.{4}/g) ?? []).map((code) => String.fromCharCode(parseInt(code, 16))).join("");
    if (subject.startsWith("%3Cmx")) return decodePercent(subject);
  }
  return null;
}

/** Return the text of a file that is not an image or document, or the XML inside of it. */
export async function readText(data: Uint8Array): Promise<string> {
  const start = toBinary(data.subarray(0, 200));
  if (start.startsWith(PNG_SIGNATURE)) return (await readPng(data)) || EMPTY;
  if (start.startsWith("%PDF-")) return (await readPdf(data)) || EMPTY;
  let encoding = "utf-8";
  if (start.startsWith("\xff\xfe")) encoding = "utf-16le";
  else if (start.startsWith("\xfe\xff")) encoding = "utf-16be";
  else encoding = /^[^<]*<\?xml[^>]*\sencoding\s*=\s*["']([\w-]+)["']/.exec(start)?.[1] ?? encoding;
  return new TextDecoder(encoding).decode(data);
}

function readSvg(root: Element): string {
  let content = attribute(root, "content").trim();
  try {
    if (content && content[0] !== "<" && content[0] !== "%") content = decodeUtf8(decodeBase64(content));
  } catch {
    return "";
  }
  return decodePercent(content);
}

/** Return the XML inside of a page, or null if there is none. */
function readHtml(text: string): string | null {
  const page = new DOMParser().parseFromString(text, "text/html");
  for (const element of page.querySelectorAll("[data-mxgraph]")) {
    try {
      const { xml } = JSON.parse(attribute(element, "data-mxgraph")) as { xml?: string };
      if (xml) return xml;
    } catch {
      continue;
    }
  }
  return null;
}

/** Return the root element of the draw.io XML in a text: that of an SVG or HTML file, or the text itself. */
export function readRoot(content: string): Element {
  let root = parseXml(content);
  if (root?.localName === "svg") root = parseXml(readSvg(root) || EMPTY);
  else if (!root || root.localName === "html") {
    const xml = readHtml(content);
    if (xml || root) root = parseXml(xml || EMPTY);
  }
  if (!root) throw new Error("The file is not a draw.io diagram: it is no valid XML");
  return root;
}
