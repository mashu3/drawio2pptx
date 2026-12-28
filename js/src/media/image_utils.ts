/** Loads images, and draws SVG images as PNG. */
import type { ConversionConfig } from "../config";
import { round } from "../numbers";
import { decodeBase64 } from "../stencil/library";

type Size = [width: number, height: number];

const MIN_SHORT_EDGE_PX = 100;
/** Of drawn SVG images. Browsers cannot draw much larger ones. */
const MAX_LONG_EDGE_PX = 8192;
/** As in browsers. */
const DEFAULT_SVG_SIZE: Size = [300, 150];
const PHOTO_QUALITY = 0.95;
/** Of the setting in photos that tells how the camera was held. */
const ORIENTATION_TAG = 0x0112;
const PX_PER_UNIT: Record<string, number> = {
  "": 1, px: 1, pt: 96 / 72, pc: 16, in: 96, cm: 96 / 2.54, mm: 96 / 25.4,
};

/** An image that PowerPoint can show. */
export interface ImageFile {
  content: Uint8Array;
  type: "png" | "jpg" | "gif" | "bmp" | "tiff";
  /** Null if it is unknown, and for SVG images with the size of their area. */
  size: Size | null;
}

function getViewBoxSize(root: Element): Size | null {
  const viewBox = (root.getAttribute("viewBox") ?? "").trim().split(/[\s,]+/).map(Number);
  return viewBox.length === 4 && viewBox[2] > 0 && viewBox[3] > 0 ? [viewBox[2], viewBox[3]] : null;
}

/** The width or height of an SVG image in px, or 0 if it has none. */
function getLength(root: Element, name: string): number {
  const match = /^\s*\+?([\d.]+(?:e[+-]?\d+)?)\s*(?:([a-z]+)\s*)?$/i.exec(root.getAttribute(name) ?? "");
  return match ? Number(match[1]) * (PX_PER_UNIT[(match[2] ?? "").toLowerCase()] ?? 0) : 0;
}

/** Return the size of an SVG image in px. The default is for what it does not tell. */
function getSvgSize(root: Element, fallback: Size = DEFAULT_SVG_SIZE): Size {
  const viewBox = getViewBoxSize(root);
  let [width, height] = [getLength(root, "width"), getLength(root, "height")];
  if (viewBox) {
    const [boxWidth, boxHeight] = viewBox;
    if (!width && !height) [width, height] = [boxWidth, boxHeight];
    [width, height] = [width || (height * boxWidth) / boxHeight, height || (width * boxHeight) / boxWidth];
  }
  return [width || fallback[0], height || fallback[1]];
}

/** The size of an image with the given width or height, or neither, that keeps its aspect ratio. */
function completeSize([ownWidth, ownHeight]: Size, width: number | null, height: number | null): Size {
  width ??= height === null ? ownWidth : (height * ownWidth) / ownHeight;
  return [width, height ?? (width * ownHeight) / ownWidth];
}

/** The size that browsers give an SVG image in HTML that has the given width or height, or neither. */
function getSvgSizeInHtml(root: Element, width: number | null, height: number | null): Size {
  let size = getSvgSize(root);
  if (getLength(root, "width") && getLength(root, "height")) {
    return completeSize(size, width, height);
  }
  if (getViewBoxSize(root) && !/^\s*none/.test(root.getAttribute("preserveAspectRatio") ?? "")) {
    return completeSize(size, width, height);
  }
  // Without an aspect ratio, what is not given has a default
  if (root.getAttribute("viewBox")) size = DEFAULT_SVG_SIZE;
  return [width ?? size[0], height ?? size[1]];
}

/**
 * Draw an SVG image as PNG. It fits into the area (px at 96 DPI) and keeps the aspect ratio of its size.
 *
 * With fillsArea, it gets the size of the area instead, as browsers do. What it shows keeps its aspect ratio only if
 * it has a viewBox, whose empty space becomes a part of the image.
 *
 * The resolution is raised for small areas, so that their short edge has at least 100 pixels, and lowered for
 * large ones, whose long edge has at most 8192 pixels.
 * The browser loads nothing that the image refers to.
 */
async function svgToPng(svg: Uint8Array, area: Size, dpi: number, fillsArea: boolean): Promise<Uint8Array | null> {
  const root = parseSvg(svg);
  if (!root) return null;
  const isSized = area[0] > 0 && area[1] > 0;
  let size = getSvgSize(root, isSized ? area : undefined);
  if (fillsArea && !getViewBoxSize(root)) root.setAttribute("preserveAspectRatio", "none");
  if (!root.getAttribute("viewBox")) root.setAttribute("viewBox", `0 0 ${size[0]} ${size[1]}`);
  const [areaW, areaH] = isSized ? area : size;
  if (fillsArea) size = [areaW, areaH];
  const wanted = Math.max(dpi / 96, MIN_SHORT_EDGE_PX / Math.min(areaW, areaH));
  const scale = Math.min(wanted, MAX_LONG_EDGE_PX / Math.max(areaW, areaH));
  let [width, height] = [Math.max(round(areaW * scale), 1), Math.max(round(areaH * scale), 1)];
  // Rounded like in resvg, which the Python version uses
  const [unitsW, unitsH] = size.map((length) => Math.ceil(length * 100 - 1e-6));
  const fitted = Math.ceil((height * unitsW) / unitsH);
  if (fitted < width) width = fitted;
  else height = Math.ceil((width * unitsH) / unitsW);

  root.setAttribute("width", String(width));
  root.setAttribute("height", String(height));
  const image = new Image(width, height);
  image.src = `data:image/svg+xml,${encodeURIComponent(new XMLSerializer().serializeToString(root))}`;
  await image.decode();
  return drawAs("image/png", image, width, height);
}

async function drawAs(
  type: "image/png" | "image/jpeg", image: CanvasImageSource, width: number, height: number,
): Promise<Uint8Array | null> {
  const canvas = document.createElement("canvas");
  [canvas.width, canvas.height] = [width, height];
  canvas.getContext("2d")!.drawImage(image, 0, 0, width, height);
  const blob = await new Promise<Blob | null>((resolve) => canvas.toBlob(resolve, type, PHOTO_QUALITY));
  return blob && new Uint8Array(await blob.arrayBuffer());
}

/** Convert a WebP, AVIF or ICO image, which PowerPoint cannot show, to PNG. */
async function webImageToPng(content: Uint8Array): Promise<Uint8Array | null> {
  const image = await createImageBitmap(new Blob([content as BlobPart]));
  return drawAs("image/png", image, image.width, image.height);
}

/** Turn a photo as the camera was held, because PowerPoint ignores this. */
async function straightenPhoto(content: Uint8Array): Promise<Uint8Array | null> {
  const image = await createImageBitmap(new Blob([content as BlobPart], { type: "image/jpeg" }));
  return drawAs("image/jpeg", image, image.width, image.height);
}

/** Decode what is written as "%20". Unlike in decodeURIComponent, a "%" can also stand for itself. */
function decodeText(text: string): string {
  return text.replace(/(%[\da-f]{2})+/gi, (codes) => (
    new TextDecoder().decode(Uint8Array.from(codes.slice(1).split("%"), (code) => parseInt(code, 16)))
  ));
}

/** Read an SVG image in the encoding that it is written in. */
function parseSvg(content: Uint8Array): Element | null {
  const [first, second] = content;
  const isUtf16 = (first === 0xff && second === 0xfe) || (first === 0xfe && second === 0xff);
  const named = /^<\?xml[^>]*\sencoding\s*=\s*["']([\w.-]+)/.exec(startOf(content))?.[1] ?? "utf-8";
  const encoding = isUtf16 ? `utf-16${first === 0xff ? "le" : "be"}` : /^utf-?16/i.test(named) ? "utf-8" : named;
  const text = new TextDecoder(encoding).decode(content);
  const root = new DOMParser().parseFromString(text, "image/svg+xml").documentElement;
  return root.localName === "svg" && !root.getElementsByTagName("parsererror").length ? root : null;
}

/** Read a data URI. draw.io leaves out ";base64", because ";" separates style entries. */
function readDataUri(uri: string): Uint8Array {
  const comma = uri.indexOf(",");
  const [header, data] = [uri.slice(0, comma), uri.slice(comma + 1)];
  const text = decodeText(data);
  if (header.includes("base64")) return decodeBase64(text);
  const plain = new TextEncoder().encode(text);
  if (!/^[A-Za-z0-9+/]+={0,2}$/.test(text) || text.length % 4) return plain;
  const decoded = decodeBase64(text);
  return header.includes("svg") && !isSvg(decoded) ? plain : decoded;
}

function startOf(content: Uint8Array): string {
  return String.fromCharCode(...content.subarray(0, 2000));
}

function isSvg(content: Uint8Array): boolean {
  // It can start with a byte order mark, and UTF-16 has zeros between the letters
  return /^(<svg|<\?xml[^]*<svg)/.test(startOf(content).replace(/^(\xef\xbb\xbf|\xff\xfe|\xfe\xff)|\0/g, ""));
}

/** Find out the type and size of an image from its first bytes. Returns null if PowerPoint cannot show it. */
function identify(content: Uint8Array): ImageFile | null {
  const start = startOf(content);
  const view = new DataView(content.buffer, content.byteOffset, content.byteLength);
  if (start.startsWith("\x89PNG\r\n\x1a\n")) {
    return { content, type: "png", size: [view.getUint32(16), view.getUint32(20)] };
  }
  if (/^GIF8[79]a/.test(start)) {
    return { content, type: "gif", size: [view.getUint16(6, true), view.getUint16(8, true)] };
  }
  if (start.startsWith("BM")) {
    return { content, type: "bmp", size: [view.getInt32(18, true), Math.abs(view.getInt32(22, true))] };
  }
  if (start.startsWith("\xff\xd8\xff")) return { content, type: "jpg", size: readJpeg(view).size };
  if (/^(II\*\0|MM\0\*)/.test(start)) return { content, type: "tiff", size: readTiffSize(view, start[0] === "I") };
  return null;
}

/** The size of a photo, as browsers show it, and how the camera was held: 1 is upright. */
function readJpeg(view: DataView): { size: Size | null; orientation: number } {
  let [position, orientation] = [2, 1];
  while (position + 9 < view.byteLength) {
    const marker = view.getUint8(position + 1);
    if (marker >= 0xc0 && marker <= 0xcf && ![0xc4, 0xc8, 0xcc].includes(marker)) {
      const [height, width] = [view.getUint16(position + 5), view.getUint16(position + 7)];
      return { size: orientation >= 5 ? [height, width] : [width, height], orientation };
    }
    const isExif = marker === 0xe1 && view.getUint32(position + 4) === 0x45786966;
    if (isExif) orientation = readOrientation(view, position + 10);
    position += marker === 0xff ? 1 : 2 + view.getUint16(position + 2);
  }
  return { size: null, orientation };
}

function readOrientation(view: DataView, start: number): number {
  try {
    const data = new DataView(view.buffer, view.byteOffset + start);
    const value = readDirectory(data, data.getUint8(0) === 0x49).get(ORIENTATION_TAG) ?? 1;
    return value >= 1 && value <= 8 ? value : 1;
  } catch {
    return 1; // broken settings do not break the photo
  }
}

/** The numbers in the first directory of a TIFF file, by their tags. */
function readDirectory(view: DataView, littleEndian: boolean): Map<number, number> {
  const directory = view.getUint32(4, littleEndian);
  const values = new Map<number, number>();
  for (let index = 0; index < view.getUint16(directory, littleEndian); index++) {
    const entry = directory + 2 + 12 * index;
    const isShort = view.getUint16(entry + 2, littleEndian) === 3;
    const value = isShort ? view.getUint16(entry + 8, littleEndian) : view.getUint32(entry + 8, littleEndian);
    values.set(view.getUint16(entry, littleEndian), value);
  }
  return values;
}

function readTiffSize(view: DataView, littleEndian: boolean): Size | null {
  const values = readDirectory(view, littleEndian);
  const [width, height] = [values.get(256), values.get(257)];
  return width && height ? [width, height] : null;
}

/**
 * Return the URL of an image that belongs to draw.io (img/...), and any other path unchanged.
 *
 * Other paths can be local files. They must never be sent to a server, because they can
 * contain names of users and folders.
 */
export function normalizeImagePath(path: string): string {
  const relative = path.replace(/^\/+/, "");
  return relative.startsWith("img/") && !path.startsWith("//") ? `https://app.diagrams.net/${relative}` : path;
}

/** Return the size of a WebP, AVIF or ICO image, or null if it is something else or broken. */
function readWebImageSize(content: Uint8Array): Size | null {
  const start = String.fromCharCode(...content.subarray(0, 10000));
  const view = new DataView(content.buffer, content.byteOffset, content.byteLength);
  let size: Size = [0, 0];
  if (/^RIFF[^]{4}WEBP/.test(start) && content.length >= 30) {
    const kind = start.slice(12, 16);
    const bits = view.getUint32(21, true);
    if (kind === "VP8 ") size = [view.getUint16(26, true) & 0x3fff, view.getUint16(28, true) & 0x3fff];
    if (kind === "VP8L") size = [(bits & 0x3fff) + 1, ((bits >>> 14) & 0x3fff) + 1];
    if (kind === "VP8X") size = [(view.getUint32(23, true) >>> 8) + 1, (view.getUint32(26, true) >>> 8) + 1];
  } else if (/^[^]{4}ftyp[^]{0,28}avi[fs]/.test(start)) {
    // The parts of an image that consists of several ones have a size too, but a smaller one
    for (const match of start.matchAll(/ispe/g)) {
      if (match.index + 16 > content.length) break;
      const [width, height] = [view.getUint32(match.index + 8), view.getUint32(match.index + 12)];
      if (width > size[0] || (width === size[0] && height > size[1])) size = [width, height];
    }
    const turn = start.indexOf("irot");
    if (turn >= 0 && start.charCodeAt(turn + 4) % 2) size.reverse();
  } else if (start.startsWith("\0\0\x01\0")) {
    // It has the same picture in several sizes. 0 stands for 256
    for (let index = 0; index < view.getUint16(4, true) && 22 + 16 * index <= content.length; index++) {
      const [width, height] = [content[6 + 16 * index] || 256, content[7 + 16 * index] || 256];
      if (width * height > size[0] * size[1]) size = [width, height];
    }
  }
  return size[0] && size[1] ? size : null;
}

/** Return the size of an image in a data URI in HTML with the given width or height, or null if it is broken. */
export function getDataUriSize(uri: string, width: number | null, height: number | null): Size | null {
  if (!uri.startsWith("data:")) return null;
  try {
    const content = readDataUri(uri);
    if (!/^[^,]*svg/i.test(uri) && !isSvg(content)) {
      const size = readWebImageSize(content) ?? identify(content)?.size;
      return size ? completeSize(size, width, height) : null;
    }
    const root = parseSvg(content);
    return root && getSvgSizeInHtml(root, width, height);
  } catch {
    return null; // broken images raise all kinds of errors
  }
}

/** Loads each image once. */
export class ImageLoader {
  private readonly images = new Map<string, Promise<ImageFile | null>>();

  constructor(private readonly config: ConversionConfig) {}

  /** Return an image for an area of the given size (px), or null if it cannot be loaded. See svgToPng for fillsArea. */
  load(source: string, area: Size, fillsArea: boolean): Promise<ImageFile | null> {
    const key = JSON.stringify([source, area, fillsArea]);
    let image = this.images.get(key);
    if (!image) {
      image = this.read(source, area, fillsArea).catch(() => null); // broken images raise all kinds of errors
      this.images.set(key, image);
    }
    return image;
  }

  /** Paths of local files are never loaded, see normalizeImagePath. */
  private async read(source: string, area: Size, fillsArea: boolean): Promise<ImageFile | null> {
    const isData = source.startsWith("data:");
    if (!isData && !(this.config.webImages && /^https?:\/\//.test(source))) return null;
    const content = isData ? readDataUri(source) : await this.config.download(source);
    const isNamedSvg = isData ? /^[^,]*svg/i.test(source) : source.toLowerCase().endsWith(".svg");
    let image: Uint8Array | null = content;
    if (isNamedSvg || isSvg(content)) {
      image = await svgToPng(content, area, this.config.dpi, fillsArea);
      if (image && fillsArea) return { content: image, type: "png", size: null };
    } else if (readWebImageSize(content)) image = await webImageToPng(content);
    const file = image && identify(image);
    if (file?.type !== "jpg") return file;
    const { buffer, byteOffset, byteLength } = file.content;
    if (readJpeg(new DataView(buffer, byteOffset, byteLength)).orientation === 1) return file;
    const turned = await straightenPhoto(file.content);
    return turned && identify(turned);
  }
}
