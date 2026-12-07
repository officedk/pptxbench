import { gunzipSync, gzipSync } from "node:zlib";

const block = 512;

export type ArchiveEntry = {
  /** The path inside the archive, using forward slashes. */
  readonly path: string;
  /** The file content. A directory carries no content. */
  readonly content?: Buffer | undefined;
};

function octal(value: number, length: number): string {
  return value.toString(8).padStart(length - 1, "0") + "\0";
}

/** Split a long path into the ustar prefix and name fields. */
function splitPath(name: string): { name: string; prefix: string } {
  if (Buffer.byteLength(name) <= 100) return { name, prefix: "" };
  const parts = name.split("/");
  for (let index = parts.length - 1; index > 0; index--) {
    const prefix = parts.slice(0, index).join("/");
    const rest = parts.slice(index).join("/");
    if (Buffer.byteLength(prefix) <= 155 && Buffer.byteLength(rest) <= 100)
      return { name: rest, prefix };
  }
  throw new Error("Path is too long for a tar archive: " + name);
}

function header(entry: ArchiveEntry): Buffer {
  const directory = entry.content === undefined;
  const raw = directory ? entry.path.replace(/\/+$/u, "") : entry.path;
  const { name, prefix } = splitPath(raw);
  const buffer = Buffer.alloc(block);
  buffer.write(directory ? name + "/" : name, 0, 100, "utf8");
  buffer.write(octal(directory ? 0o755 : 0o644, 8), 100, 8, "utf8");
  buffer.write(octal(0, 8), 108, 8, "utf8");
  buffer.write(octal(0, 8), 116, 8, "utf8");
  buffer.write(octal(entry.content?.length ?? 0, 12), 124, 12, "utf8");
  buffer.write(octal(0, 12), 136, 12, "utf8");
  buffer.write("        ", 148, 8, "utf8");
  buffer.write(directory ? "5" : "0", 156, 1, "utf8");
  buffer.write("ustar\0", 257, 6, "utf8");
  buffer.write("00", 263, 2, "utf8");
  buffer.write("root", 265, 32, "utf8");
  buffer.write("root", 297, 32, "utf8");
  buffer.write(prefix, 345, 155, "utf8");
  let sum = 0;
  for (const byte of buffer) sum += byte;
  buffer.write(sum.toString(8).padStart(6, "0") + "\0 ", 148, 8, "utf8");
  return buffer;
}

/** Pack entries into a deterministic gzip-compressed tar archive. */
export function createArchive(entries: readonly ArchiveEntry[]): Buffer {
  const chunks: Buffer[] = [];
  for (const entry of entries) {
    chunks.push(header(entry));
    if (entry.content === undefined) continue;
    const padded = Math.ceil(entry.content.length / block) * block;
    const data = Buffer.alloc(padded);
    entry.content.copy(data);
    chunks.push(data);
  }
  chunks.push(Buffer.alloc(block * 2));
  return gzipSync(Buffer.concat(chunks), { level: 9 });
}

function readTarString(buffer: Buffer, start: number, length: number): string {
  const slice = buffer.subarray(start, start + length);
  const zero = slice.indexOf(0);
  return slice.subarray(0, zero < 0 ? slice.length : zero).toString("utf8");
}

function readTarOctal(buffer: Buffer, start: number, length: number): number {
  const raw = readTarString(buffer, start, length).trim();
  if (raw === "") return 0;
  const parsed = Number.parseInt(raw, 8);
  if (!Number.isFinite(parsed) || parsed < 0)
    throw new Error(`Invalid tar octal field: ${raw}`);
  return parsed;
}

function normalizeTarPath(entryPath: string): string {
  return entryPath.replace(/^\.\/+/u, "").replace(/\/+$/u, "");
}

function parsePaxPath(data: Buffer): string | undefined {
  let offset = 0;
  while (offset < data.length) {
    const space = data.indexOf(0x20, offset);
    if (space < 0) break;
    const lengthText = data.subarray(offset, space).toString("ascii");
    const recordLength = Number.parseInt(lengthText, 10);
    if (
      !Number.isFinite(recordLength) ||
      recordLength <= space - offset + 1 ||
      offset + recordLength > data.length
    ) {
      break;
    }
    const record = data
      .subarray(space + 1, offset + recordLength)
      .toString("utf8");
    if (record.startsWith("path=")) {
      return record.slice("path=".length).replace(/\n$/u, "");
    }
    offset += recordLength;
  }
  return undefined;
}

/** Extract one regular file by normalized relative path from a gzipped tar archive. */
export function extractTarEntry(
  archive: Buffer,
  targetPath: string,
): Buffer | undefined {
  const raw = gunzipSync(archive);
  const wanted = normalizeTarPath(targetPath);
  let offset = 0;
  let nextPath: string | undefined;

  while (offset + block <= raw.length) {
    const chunk = raw.subarray(offset, offset + block);
    if (chunk.every((byte) => byte === 0)) break;
    offset += block;

    const size = readTarOctal(chunk, 124, 12);
    const typeFlag = String.fromCharCode(chunk[156] ?? 0);
    const name = readTarString(chunk, 0, 100);
    const prefix = readTarString(chunk, 345, 155);
    const dataEnd = offset + size;
    if (dataEnd > raw.length)
      throw new Error("Truncated tar archive entry data.");
    const content = raw.subarray(offset, dataEnd);
    offset += Math.ceil(size / block) * block;

    if (typeFlag === "L") {
      nextPath = content.toString("utf8").replace(/\0+$/u, "");
      continue;
    }
    if (typeFlag === "x") {
      nextPath = parsePaxPath(content) ?? nextPath;
      continue;
    }

    const fullPath =
      nextPath ?? (prefix.length > 0 ? `${prefix}/${name}` : name);
    nextPath = undefined;

    if (
      (typeFlag === "0" || typeFlag === "\0") &&
      normalizeTarPath(fullPath) === wanted
    ) {
      return Buffer.from(content);
    }
  }
  return undefined;
}
