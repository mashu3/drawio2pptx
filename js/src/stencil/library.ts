/**
 * draw.io stencil library access.
 *
 * draw.io describes most library icons (AWS, Azure, Cisco, ...) as vector stencils and ships all of
 * them in one file, stencils.min.js. This module downloads that file and looks up single stencils by
 * their draw.io shape name. The scripts of the shapes that draw.io draws in code are downloaded in the same
 * way, one file for each library. No stencil data and no script is distributed with drawio2pptx.
 *
 * A fixed, tested release is used first. Only shapes missing from it are looked up in the
 * current draw.io version, so a format change there cannot break shapes that already work.
 */
import type { ConversionConfig } from "../config";
import { attribute, findAll, parseXml } from "../dom";
import type { ConversionLogger } from "../logger";
import { MAX_INFLATED_BYTES, readStream } from "../streams";
import { findScript, ShapeScripts } from "./shape_scripts";

export const DRAWIO_VERSION = "v32.8.2";
const bundleUrl = (ref: string) =>
  `https://raw.githubusercontent.com/jgraph/drawio/${ref}/src/main/webapp/js/stencils.min.js`;
const scriptUrl = (name: string) =>
  `https://raw.githubusercontent.com/jgraph/drawio/${DRAWIO_VERSION}/src/main/webapp/shapes/${name}.js`;
const URLS = [bundleUrl(DRAWIO_VERSION), bundleUrl("dev")];

/** Of a stencil in a style. */
const MAX_INLINE_BYTES = 10 * 2 ** 20;

const DRAW_TAGS = new Set([
  "move", "line", "quad", "curve", "arc", "rect", "roundrect", "ellipse", "text", "image", "include-shape",
]);

function normalizeName(name: string): string {
  return name.trim().toLowerCase().replaceAll(" ", "_");
}

/** Decompress raw deflate data. Throws if there would be more than the limit. */
export async function inflate(data: Uint8Array, limit = MAX_INFLATED_BYTES): Promise<Uint8Array> {
  const stream = new Blob([data as Uint8Array<ArrayBuffer>]).stream().pipeThrough(new DecompressionStream("deflate-raw"));
  return readStream(stream, limit);
}

export function decodeBase64(text: string): Uint8Array {
  return Uint8Array.from(atob(text), (char) => char.charCodeAt(0));
}

/**
 * Decode one library of the bundle into its <shapes> element, or only that element without its content.
 *
 * The layout follows `decode` in draw.io's stencils.min.js: five streams (operations, x values,
 * y values, other numbers, strings). Numbers are zigzag varints in 1/1000 units, stored as the
 * difference from the previous value.
 */
export function decodeStencils(data: Uint8Array, rootOnly = false): Element {
  const header = new DataView(data.buffer, data.byteOffset, 20);
  const streams: Uint8Array[] = [];
  let offset = 20;
  for (let index = 0; index < 5; index++) {
    const size = header.getUint32(4 * index);
    streams.push(data.subarray(offset, offset + size));
    offset += size;
  }
  const strings = new TextDecoder().decode(streams[4]).split("\0");
  const positions = [0, 0, 0, 0];
  const readByte = (stream: number): number => streams[stream][positions[stream]++];
  const readNumber = (stream: number): number => {
    let [value, factor, byte] = [0, 1, 0];
    do {
      byte = readByte(stream);
      value += (byte & 127) * factor;
      factor *= 128;
    } while (byte & 128);
    return value % 2 ? -(value + 1) / 2 : value / 2;
  };

  let nextString = 0;
  const tagNames: string[] = [];
  const attributeNames: string[] = [];
  const document = new Document();
  let current: Node = document;
  let [x, y] = [0, 0];
  let previous = new Map<string, number>();
  while (positions[0] < streams[0].length) {
    const op = readByte(0);
    if (op === 255) {
      current = current.parentNode!;
      continue;
    }
    if (op >> 1 === tagNames.length) tagNames.push(strings[nextString++]);
    const tag = tagNames[op >> 1];
    const element = document.createElement(tag);
    current.appendChild(element);
    if (tag === "shape") {
      [x, y] = [0, 0];
      previous = new Map();
    }
    for (let count = readByte(0); count > 0; count--) {
      const id = readByte(0);
      if (id === attributeNames.length) attributeNames.push(strings[nextString++]);
      const name = attributeNames[id];
      if (!readByte(0)) {
        element.setAttribute(name, strings[nextString++]);
        continue;
      }
      let value: number;
      if (DRAW_TAGS.has(tag) && /^x[123]?$/.test(name)) {
        value = x += readNumber(1);
      } else if (DRAW_TAGS.has(tag) && /^y[123]?$/.test(name)) {
        value = y += readNumber(2);
      } else {
        value = (previous.get(`${tag} ${name}`) ?? 0) + readNumber(3);
        previous.set(`${tag} ${name}`, value);
      }
      element.setAttribute(name, String(value / 1000));
    }
    if (rootOnly) return element;
    if (!(op & 1)) current = element;
  }
  return document.documentElement;
}

/** Read a stencil that is part of a style: stencil(…) with compressed XML. Returns null if unreadable. */
export async function readInlineStencil(shape: string): Promise<Element | null> {
  try {
    const data = await inflate(decodeBase64(shape.replace(/^stencil\(|\)$/g, "")), MAX_INLINE_BYTES);
    const stencil = parseXml(decodeURIComponent(new TextDecoder().decode(data)));
    return stencil?.tagName === "shape" ? stencil : null;
  } catch {
    return null;
  }
}

/** All stencil libraries of one draw.io version. Libraries are decoded on first use. */
export class StencilBundle {
  private readonly shapes = new Map<string, Map<string, Element>>();

  private constructor(private readonly data: Map<string, Uint8Array>) {}

  static async read(text: string): Promise<StencilBundle> {
    const data = new Map<string, Uint8Array>();
    for (const [, encoded] of text.matchAll(/f\['[^']+'\]\s*=\s*'([^']*)'/g)) {
      const library = await inflate(decodeBase64(encoded));
      const name = attribute(decodeStencils(library, true), "name");
      if (name) data.set(name.toLowerCase(), library);
    }
    if (!data.size) throw new Error("no stencil libraries found");
    return new StencilBundle(data);
  }

  find(shapeName: string): Element | null {
    const words = shapeName.toLowerCase().split(".");
    // Names of shapes can contain dots themselves, e.g. "last.fm"
    for (let count = words.length - 1; count > 0; count--) {
      const library = this.open(words.slice(0, count).join("."));
      const stencil = library?.get(normalizeName(words.slice(count).join(".")));
      if (stencil) return stencil;
    }
    return null;
  }

  private open(library: string): Map<string, Element> | undefined {
    const data = this.data.get(library);
    if (data && !this.shapes.has(library)) {
      const shapes = findAll(decodeStencils(data), "shape");
      this.shapes.set(library, new Map(shapes.map((shape) => [normalizeName(attribute(shape, "name")), shape])));
    }
    return this.shapes.get(library);
  }
}

function readScripts(text: string): ShapeScripts {
  if (!text.trim()) throw new Error("the file is empty");
  const scripts = new ShapeScripts();
  scripts.load(text);
  return scripts;
}

type Download = ConversionConfig["download"];

/** Files are shared between conversions with the same way to download them. */
const bundles = new WeakMap<Download, Map<string, Promise<StencilBundle>>>();
const scripts = new WeakMap<Download, Map<string, Promise<ShapeScripts>>>();

/** Finds stencils by draw.io shape name (e.g. mxgraph.aws4.s3). */
export class StencilLibrary {
  private readonly unavailable = new Set<string>();

  constructor(private readonly config: ConversionConfig, private readonly logger: ConversionLogger) {}

  async find(shapeName: string | null | undefined): Promise<Element | null> {
    if (!shapeName?.toLowerCase().startsWith("mxgraph.")) return null;
    for (const url of URLS) {
      const stencil = (await this.open(bundles, url, StencilBundle.read, "stencils from "))?.find(shapeName);
      if (stencil) return stencil;
    }
    return null;
  }

  /** The scripts that draw this shape, or null if draw.io has none for it. */
  async findScripts(shapeType: string): Promise<ShapeScripts | null> {
    const file = findScript(shapeType);
    const found = file ? await this.open(scripts, scriptUrl(file), readScripts, "shapes from ") : null;
    return found?.shapes.has(shapeType) ? found : null;
  }

  /** Download a file and read it, unless that has been done before. */
  private async open<T>(
    files: WeakMap<Download, Map<string, Promise<T>>>, url: string, read: (text: string) => T | Promise<T>,
    kind: string,
  ): Promise<T | null> {
    if (this.unavailable.has(url)) return null;
    const { download } = this.config;
    if (!files.has(download)) files.set(download, new Map());
    const loaded = files.get(download)!;
    if (!loaded.has(url)) loaded.set(url, download(url).then((data) => read(new TextDecoder().decode(data))));
    try {
      return await loaded.get(url)!;
    } catch (error) {
      loaded.delete(url); // the next conversion tries again
      this.unavailable.add(url);
      this.logger.warn(`Could not load the draw.io ${kind}${url}: ${error}`);
      return null;
    }
  }
}
