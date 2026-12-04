import { execFile } from "node:child_process";
import { createHash } from "node:crypto";
import { cp, mkdtemp, readFile, stat } from "node:fs/promises";
import { join, resolve } from "node:path";
import { promisify } from "node:util";

const exec = promisify(execFile);

/** Copy a tarball or pack a built local package, then fingerprint the staged archive. */
export async function putArtifact(
  input: string,
  destination: string,
  staging: string,
): Promise<string> {
  const source = resolve(input);
  const info = await stat(source);
  if (info.isDirectory()) {
    const packing = await mkdtemp(join(staging, "npm-pack-"));
    const { stdout } = await exec(
      "npm",
      [
        "pack",
        source,
        "--pack-destination",
        packing,
        "--ignore-scripts",
        "--json",
      ],
      { cwd: staging },
    );
    const [{ filename }] = JSON.parse(stdout) as [{ filename: string }];
    await cp(join(packing, filename), destination);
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
