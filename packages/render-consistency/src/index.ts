import {
  mkdir,
  mkdtemp,
  readFile,
  readdir,
  realpath,
  rename,
  rm,
  lstat,
  rmdir,
} from "node:fs/promises";
import path from "node:path";

import { compareGroups } from "./compute.ts";
import { readInput } from "./input.ts";
import { validateOutput, writeOutput } from "./output/index.ts";

export { readInput } from "./input.ts";
export { compareGroups, comparePixels, comparePage } from "./compute.ts";
export { drawComparison } from "./figure.ts";
export { validateOutput } from "./output/index.ts";

async function canonicalPath(target: string): Promise<string> {
  try {
    return await realpath(target);
  } catch (error) {
    if (!hasCode(error, "ENOENT")) throw error;
    return path.join(
      await canonicalPath(path.dirname(target)),
      path.basename(target),
    );
  }
}

function contains(parent: string, child: string): boolean {
  const rel = path.relative(parent, child);
  return (
    rel !== ".." && !rel.startsWith(".." + path.sep) && !path.isAbsolute(rel)
  );
}

async function verifyIdentical(work: string, dest: string, target: string) {
  // The existing package is reusable only if every generated file matches.
  // Extra files such as a reader's annotations stay in place.
  for (const entry of await readdir(work, {
    recursive: true,
    withFileTypes: true,
  })) {
    if (!entry.isFile()) continue;
    const generated = path.join(entry.parentPath, entry.name);
    const name = path.relative(work, generated);
    const current = path.join(dest, name);
    let identical = false;
    try {
      identical =
        (await realpath(current)) === path.join(target, name) &&
        (await lstat(current)).isFile() &&
        (await readFile(generated)).equals(await readFile(current));
    } catch (readError) {
      if (!hasCode(readError, "ENOENT")) throw readError;
    }
    if (!identical)
      throw new Error(
        "Destination contains different files. Use a new or empty output directory: " +
          dest,
      );
  }
}

/** Publish a fully validated directory with one rename. An identical run can share
 * its destination, including when a second process publishes there first. */
export async function compare(
  inputDirectory: string,
  outputDirectory: string,
): Promise<void> {
  const source = await realpath(inputDirectory);
  const dest = path.resolve(outputDirectory);
  const target = await canonicalPath(dest);
  if (contains(source, target) || contains(target, source))
    throw new Error("Input and output directories must be disjoint");
  const input = await readInput(source);
  const pairs = compareGroups(input);
  const { version } = JSON.parse(
    await readFile(new URL("../package.json", import.meta.url), "utf8"),
  ) as { version: string };
  const parent = path.dirname(dest);
  await mkdir(parent, { recursive: true });
  const work = await mkdtemp(path.join(parent, ".pptxbench-"));
  try {
    await writeOutput(work, input, pairs, version);
    await validateOutput(work);
    // Windows cannot rename over an empty directory. rmdir is atomic and can
    // only remove an empty destination, even if another publisher races us.
    try {
      await rmdir(dest);
    } catch (error) {
      if (!hasCode(error, "ENOENT", "ENOTEMPTY", "EEXIST")) throw error;
    }
    try {
      await rename(work, dest);
    } catch (error) {
      if (!hasCode(error, "ENOTEMPTY", "EEXIST", "EPERM", "EACCES"))
        throw error;
      if (!(await lstat(dest)).isDirectory()) throw error;
      await verifyIdentical(work, dest, target);
    }
  } finally {
    await rm(work, { recursive: true, force: true });
  }
}

function hasCode(error: unknown, ...codes: string[]): boolean {
  return (
    error instanceof Error &&
    "code" in error &&
    codes.includes(String(error.code))
  );
}
