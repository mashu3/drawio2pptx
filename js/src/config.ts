/** Settings of a conversion, and the size of slides. */
import { readStream } from "./streams";

/** Slide size (px) if the page has none, and the smallest and largest one PowerPoint opens (1 and 56 inches). */
export const DEFAULT_SLIDE_SIZE_PX: [number, number] = [960, 720];
export const MIN_SLIDE_SIZE_PX = 96;
export const MAX_SLIDE_SIZE_PX = 5376;

/** Space (px) around a diagram that is larger than its page. */
export const SLIDE_MARGIN_PX = 20;

export interface ConversionConfig {
  /** Resolution of SVG images. */
  dpi: number;
  /** Fonts to use instead of others, by name. */
  fontReplacements: Record<string, string>;
  /** Whether images are loaded from the addresses in a diagram. */
  webImages: boolean;
  /** Loads images and the stencils of draw.io. Throws if the file is not available. */
  download: (url: string) => Promise<Uint8Array>;
}

const DOWNLOAD_TIMEOUT_MS = 60_000;
const MAX_DOWNLOAD_BYTES = 50 * 2 ** 20;

async function download(url: string): Promise<Uint8Array> {
  const signal = AbortSignal.timeout(DOWNLOAD_TIMEOUT_MS);
  const response = await fetch(url, { credentials: "omit", referrerPolicy: "no-referrer", signal });
  if (!response.ok) throw new Error(`${url}: ${response.status}`);
  return response.body ? readStream(response.body, MAX_DOWNLOAD_BYTES) : new Uint8Array();
}

export const defaultConfig: ConversionConfig = { dpi: 192, fontReplacements: {}, webImages: true, download };
