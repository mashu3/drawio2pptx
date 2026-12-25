/** Converts a draw.io file to a PowerPoint file. */
import { defaultConfig, type ConversionConfig } from "./config";
import { loadPages } from "./loader/drawio_loader";
import { ConversionLogger } from "./logger";
import { createPackage } from "./writer/package";
import { writePages } from "./writer/pptx_writer";

/** The file has no diagram to convert. */
export class NoDiagramError extends Error {
  override name = "NoDiagramError";
}

export interface ConversionResult {
  /** The PowerPoint file. */
  pptx: Blob;
  /** A message for everything that could not be drawn as in draw.io. */
  warnings: string[];
}

async function readSource(source: string | Blob | ArrayBuffer): Promise<string> {
  if (typeof source === "string") return source.replace(/^\ufeff/, "");
  const content = new Uint8Array(source instanceof Blob ? await source.arrayBuffer() : source);
  let encoding = "utf-8";
  if (content[0] === 0xff && content[1] === 0xfe) encoding = "utf-16le";
  else if (content[0] === 0xfe && content[1] === 0xff) encoding = "utf-16be";
  else {
    const start = new TextDecoder("latin1").decode(content.subarray(0, 200));
    encoding = /^[^<]*<\?xml[^>]*\sencoding\s*=\s*["']([\w-]+)["']/.exec(start)?.[1] ?? encoding;
  }
  return new TextDecoder(encoding).decode(content);
}

/**
 * Convert a draw.io file to a PowerPoint file.
 *
 * The source is the content of a .drawio or .xml file. Throws a NoDiagramError if it has no diagram.
 */
export async function convert(
  source: string | Blob | ArrayBuffer, options: Partial<ConversionConfig> = {},
): Promise<ConversionResult> {
  const config = { ...defaultConfig, ...options };
  const logger = new ConversionLogger();
  const pages = await loadPages(await readSource(source), config, logger);
  if (!pages.length) throw new NoDiagramError("No diagrams found in file");
  const pptx = await createPackage(await writePages(pages, config, logger));
  return { pptx, warnings: logger.warnings };
}
