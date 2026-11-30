import {
  mkdir,
  mkdtemp,
  readFile,
  readdir,
  realpath,
  rename,
  rm,
  lstat,
} from "node:fs/promises";
import path from "node:path";

import { compareGroups } from "./compute.ts";
import { readInput } from "./input.ts";
import { validateOutput, writeOutput } from "./output/index.ts";

export { readInput } from "./input.ts";
export { compareGroups, comparePixels } from "./compute.ts";
export { drawComparison } from "./figure.ts";
export { validateOutput } from "./output/index.ts";

function notFound(error: unknown): boolean {
  return error instanceof Error && "code" in error && error.code === "ENOENT";
}

async function canonicalPath(target: string): Promise<string> {
  try {
    return await realpath(target);
  } catch (error) {
    if (!notFound(error)) throw error;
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

/** Publish only an independently validated package. A retry may replace a previous
 * report, but never consumes its own input or overwrites unrelated user files. */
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
  const lock = path.join(parent, "." + path.basename(dest) + ".pptxbench-lock");
  await mkdir(lock);
  let work: string | undefined;
  let previous: string | undefined;
  try {
    let existing = false;
    try {
      const stat = await lstat(dest);
      if (!stat.isDirectory())
        throw new Error("Expected an output directory: " + dest);
      existing = true;
    } catch (error) {
      if (!notFound(error)) throw error;
    }
    if (existing && (await readdir(dest)).length) await validateOutput(dest);
    work = await mkdtemp(path.join(parent, ".pptxbench-"));
    const next = path.join(work, "next");
    await mkdir(next);
    await writeOutput(next, input, pairs, version);
    await validateOutput(next);
    if (existing) {
      const backup = path.join(work, "previous");
      await rename(dest, backup);
      previous = backup;
    }
    try {
      await rename(next, dest);
    } catch (error) {
      if (previous) await rename(previous, dest);
      previous = undefined;
      throw error;
    }
    previous = undefined;
  } finally {
    // Keep the backup available if even the filesystem rollback failed.
    try {
      if (work && !previous) await rm(work, { recursive: true, force: true });
    } finally {
      await rm(lock, { recursive: true, force: true });
    }
  }
}
