import { crc32 } from "node:zlib";

import sharp from "sharp";

const signature = Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]);

/** Both package boundaries require one complete static PNG. Display decoders
 * can recover partially written files, which would turn lost pixels into scores. */
export async function inspectPng(bytes: Buffer) {
  if (!bytes.subarray(0, 8).equals(signature))
    throw new Error("Expected a PNG");
  let offset = 8;
  while (offset + 12 <= bytes.length) {
    const length = bytes.readUInt32BE(offset);
    const end = offset + 8 + length;
    const type = bytes.toString("ascii", offset + 4, offset + 8);
    if (
      end + 4 > bytes.length ||
      crc32(bytes.subarray(offset + 4, end)) !== bytes.readUInt32BE(end)
    )
      throw new Error("Incomplete or corrupt PNG chunk");
    if (type === "acTL") throw new Error("Expected a static PNG");
    offset = end + 4;
    if (type === "IEND") {
      if (length !== 0 || offset !== bytes.length) break;
      const { info } = await sharp(bytes, { failOn: "warning" })
        .raw()
        .toBuffer({ resolveWithObject: true });
      return { width: info.width, height: info.height };
    }
  }
  throw new Error("Missing PNG end marker");
}
