import { createHash } from "node:crypto";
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

/** Hash every regular file in UTF-8 path order, including files dropped by
 * retain. The returned buffers are the same bytes used to compute the digest. */
export async function readInputTree(
  root: string,
  retain: (name: string) => boolean = () => true,
): Promise<{ inputSha256: string; files: Map<string, Buffer> }> {
  const names = (await listFiles(root))
    .map((name) => Buffer.from(name))
    .sort((left, right) => left.compare(right));
  const hash = createHash("sha256");
  const files = new Map<string, Buffer>();
  const length = Buffer.alloc(8);
  for (const nameBytes of names) {
    const name = nameBytes.toString();
    const bytes = await readFile(path.join(root, name));
    for (const field of [nameBytes, bytes]) {
      length.writeBigUInt64BE(BigInt(field.length));
      hash.update(length).update(field);
    }
    if (retain(name)) files.set(name, bytes);
  }
  return { inputSha256: hash.digest("hex"), files };
}
