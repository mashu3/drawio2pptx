/** Converts a draw.io file to a PowerPoint file. */
import { defaultConfig, type ConversionConfig } from "./config";
import { loadPages } from "./loader/drawio_loader";
import { readText } from "./loader/files";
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
  return readText(new Uint8Array(source instanceof Blob ? await source.arrayBuffer() : source));
}

/**
 * Convert a draw.io file to a PowerPoint file.
 *
 * The source is the content of a .drawio or .xml file, or of a PNG, SVG, HTML or PDF file that
 * contains a copy of its diagram. Throws a NoDiagramError if it has no diagram.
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
