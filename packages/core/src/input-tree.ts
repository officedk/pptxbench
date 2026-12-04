import { createHash, type Hash } from "node:crypto";
import { readFile, readdir } from "node:fs/promises";
import path from "node:path";

async function listFiles(root: string, prefix = ""): Promise<string[]> {
  const names: string[] = [];
  for (const item of await readdir(path.join(root, prefix), {
    withFileTypes: true,
  })) {
    const name = path.posix.join(prefix, item.name);
    if (item.isFile()) names.push(name);
    else if (item.isDirectory()) names.push(...(await listFiles(root, name)));
    else throw new Error("Expected a regular file or directory: " + name);
  }
  return names;
}

export type InputTree = {
  inputSha256: string;
  files: Map<string, Buffer>;
};

function hashFile(hash: Hash, name: Buffer, bytes: Buffer): void {
  const length = Buffer.allocUnsafe(8);
  for (const field of [name, bytes]) {
    length.writeBigUInt64BE(BigInt(field.length));
    hash.update(length).update(field);
  }
}

/** Hash every regular file in UTF-8 path order, including files dropped by
 * retain. The returned buffers are the same bytes used to compute the digest. */
export async function readInputTree(
  root: string,
  retain: (name: string) => boolean = () => true,
): Promise<InputTree> {
  return readTree(root, retain);
}

async function readTree(
  root: string,
  retain: (name: string) => boolean,
  visitFile?: (name: string, bytes: Buffer) => void,
): Promise<InputTree> {
  const names = (await listFiles(root))
    .map((name) => Buffer.from(name))
    .sort((left, right) => left.compare(right));
  const hash = createHash("sha256");
  const files = new Map<string, Buffer>();
  for (const nameBytes of names) {
    const name = nameBytes.toString();
    const bytes = await readFile(path.join(root, name));
    hashFile(hash, nameBytes, bytes);
    visitFile?.(name, bytes);
    if (retain(name)) files.set(name, bytes);
  }
  return { inputSha256: hash.digest("hex"), files };
}

/** Read each immediate sample directory in file-tree order. The returned SHA-256
 * covers the full suite tree, including root files. Each sample is released
 * after its callback so the caller can process suites one sample at a time. */
export async function readSuiteInputTrees(
  root: string,
  visitSample: (id: string, sample: InputTree) => Promise<void>,
  retain: (name: string) => boolean = () => true,
): Promise<string> {
  const entries = (await readdir(root, { withFileTypes: true }))
    .map((entry) => ({
      entry,
      prefix: Buffer.from(entry.name + (entry.isDirectory() ? "/" : "")),
    }))
    .sort((a, b) => a.prefix.compare(b.prefix));
  if (!entries.some(({ entry }) => entry.isDirectory()))
    throw new Error("Expected at least one sample directory in the suite");

  const hash = createHash("sha256");
  for (const { entry, prefix } of entries) {
    const item = path.join(root, entry.name);
    if (entry.isDirectory()) {
      const sample = await readTree(item, retain, (name, bytes) => {
        hashFile(hash, Buffer.concat([prefix, Buffer.from(name)]), bytes);
      });
      await visitSample(entry.name, sample);
    } else if (entry.isFile()) {
      hashFile(hash, prefix, await readFile(item));
    } else {
      throw new Error("Expected a regular file or directory: " + entry.name);
    }
  }
  return hash.digest("hex");
}
