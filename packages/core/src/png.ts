import { crc32 } from "node:zlib";

import { createCanvas, loadImage } from "@napi-rs/canvas";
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

export type ImageIssue =
  | { status: "missing"; reason?: string }
  | { status: "invalid-png" }
  | { status: "size-mismatch"; actual: { width: number; height: number } };

export type Capture = ImageIssue | { status: "ok"; png: Buffer; rgb: Buffer };

/** Decode a complete PNG to opaque sRGB, retaining the submitted PNG bytes. */
export async function decodePng(
  png: Buffer,
  size: { width: number; height: number },
): Promise<Exclude<Capture, { status: "missing" }>> {
  try {
    const meta = await inspectPng(png);
    if (meta.width !== size.width || meta.height !== size.height)
      return { status: "size-mismatch", actual: meta };
    // Skia interprets embedded ICC profiles and PNG gamma/chromaticities when
    // painting into the sRGB canvas.
    const canvas = createCanvas(size.width, size.height);
    const context = canvas.getContext("2d", { colorSpace: "srgb" });
    context.fillStyle = "white";
    context.fillRect(0, 0, size.width, size.height);
    context.drawImage(await loadImage(png), 0, 0);
    const rgba = context.getImageData(0, 0, size.width, size.height).data;
    const rgb = Buffer.allocUnsafe(size.width * size.height * 3);
    for (let source = 0, target = 0; source < rgba.length; source += 4) {
      rgb[target++] = rgba[source]!;
      rgb[target++] = rgba[source + 1]!;
      rgb[target++] = rgba[source + 2]!;
    }
    return { status: "ok", png, rgb };
  } catch {
    return { status: "invalid-png" };
  }
}
