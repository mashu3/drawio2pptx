/** Reads data that can come from anyone, without letting it fill the memory. */

/** Of decompressed data. */
export const MAX_INFLATED_BYTES = 100 * 2 ** 20;

/** Return the content of a stream. Throws if there is more than the limit. */
export async function readStream(stream: ReadableStream<Uint8Array>, limit: number): Promise<Uint8Array> {
  const chunks: Uint8Array[] = [];
  const reader = stream.getReader();
  let size = 0;
  for (let part = await reader.read(); !part.done; part = await reader.read()) {
    size += part.value.length;
    if (size > limit) {
      await reader.cancel();
      throw new Error("the data is too large");
    }
    chunks.push(part.value);
  }
  const content = new Uint8Array(size);
  let position = 0;
  for (const chunk of chunks) {
    content.set(chunk, position);
    position += chunk.length;
  }
  return content;
}
