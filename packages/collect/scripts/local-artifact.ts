import { execFile } from "node:child_process";
import { createHash } from "node:crypto";
import { cp, readFile, stat } from "node:fs/promises";
import { resolve } from "node:path";
import { promisify } from "node:util";

const exec = promisify(execFile);

/** Copy a tarball or pack a built local package, then fingerprint the staged archive. */
export async function putArtifact(
  input: string,
  destination: string,
): Promise<string> {
  const source = resolve(input);
  const info = await stat(source);
  if (info.isDirectory()) {
    // pnpm resolves the source workspace's catalog and workspace dependency specifiers.
    await exec("pnpm", [
      "--dir",
      source,
      "--config.ignore-scripts=true",
      "pack",
      "--out",
      destination,
      "--silent",
    ]);
  } else {
    if (!info.isFile() || !source.endsWith(".tgz"))
      throw new Error(
        `Expected a .tgz artifact or package directory: ${source}`,
      );
    await cp(source, destination);
  }
  return createHash("sha256")
    .update(await readFile(destination))
    .digest("hex");
}
