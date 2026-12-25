/** Writes ZIP files. */

const CRC_TABLE = Uint32Array.from({ length: 256 }, (_, index) => {
  let value = index;
  for (let bit = 0; bit < 8; bit++) value = value & 1 ? (value >>> 1) ^ 0xedb88320 : value >>> 1;
  return value;
});

function crc32(data: Uint8Array): number {
  let crc = 0xffffffff;
  for (const byte of data) crc = (crc >>> 8) ^ CRC_TABLE[(crc ^ byte) & 255];
  return (crc ^ 0xffffffff) >>> 0;
}

async function deflate(data: Uint8Array): Promise<Uint8Array> {
  const stream = new Blob([data as Uint8Array<ArrayBuffer>]).stream().pipeThrough(new CompressionStream("deflate-raw"));
  return new Uint8Array(await new Response(stream).arrayBuffer());
}

/** Join numbers of 2 or 4 bytes. */
function record(...fields: [size: 2 | 4, value: number][]): Uint8Array {
  const bytes = fields.flatMap(([size, value]) => Array.from({ length: size }, (_, index) => (value >>> (8 * index)) & 255));
  return Uint8Array.from(bytes);
}

/** 1 January 1980, the first date that ZIP files can have. */
const DATE = 0x21;

/** Create a ZIP file. The names of the files have to be ASCII. */
export async function createZip(files: Map<string, string | Uint8Array>, type: string): Promise<Blob> {
  const content: Uint8Array[] = [];
  const directory: Uint8Array[] = [];
  let offset = 0;
  for (const [path, file] of files) {
    const name = new TextEncoder().encode(path);
    const data = typeof file === "string" ? new TextEncoder().encode(file) : file;
    const packed = await deflate(data);
    const info: [2 | 4, number][] = [
      [2, 20], [2, 0], [2, 8], [2, 0], [2, DATE], [4, crc32(data)], [4, packed.length], [4, data.length],
      [2, name.length], [2, 0],
    ];
    const header = record([4, 0x04034b50], ...info);
    content.push(header, name, packed);
    directory.push(record([4, 0x02014b50], [2, 20], ...info, [2, 0], [2, 0], [2, 0], [4, 0], [4, offset]), name);
    offset += header.length + name.length + packed.length;
  }
  const size = directory.reduce((total, part) => total + part.length, 0);
  const end = record(
    [4, 0x06054b50], [2, 0], [2, 0], [2, files.size], [2, files.size], [4, size], [4, offset], [2, 0],
  );
  return new Blob([...content, ...directory, end] as Uint8Array<ArrayBuffer>[], { type });
}
