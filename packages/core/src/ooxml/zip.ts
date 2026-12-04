import { once } from "node:events";
import type { Readable } from "node:stream";
import { crc32 } from "node:zlib";

import { fromBuffer, type Entry, type ZipFile } from "yauzl";

export async function openZip(bytes: Uint8Array) {
  const zip = await new Promise<ZipFile>((resolve, reject) => {
    fromBuffer(
      Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength),
      { lazyEntries: true, strictFileNames: true },
      (error, file) => (error ? reject(error) : resolve(file)),
    );
  });
  const entries: Entry[] = [];
  for (let i = 0; i < zip.entryCount; i++) {
    const next = once(zip, "entry") as Promise<[Entry]>;
    zip.readEntry();
    const [entry] = await next;
    entries.push(entry);
  }
  return { zip, entries };
}

/** Check the CRC of every decompressed member and retain bytes only when needed. */
export async function readZipEntry(
  zip: ZipFile,
  entry: Entry,
  retain: boolean,
) {
  const stream = await new Promise<Readable>((resolve, reject) => {
    zip.openReadStream(entry, (error, reader) =>
      error ? reject(error) : resolve(reader),
    );
  });
  const chunks: Buffer[] = [];
  let checksum = 0;
  for await (const chunk of stream as AsyncIterable<Buffer>) {
    checksum = crc32(chunk, checksum);
    if (retain) chunks.push(chunk);
  }
  if (checksum !== entry.crc32)
    throw new Error(`ZIP checksum mismatch for ${entry.fileName}`);
  return Buffer.concat(chunks);
}
