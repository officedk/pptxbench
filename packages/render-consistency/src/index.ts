import { readFile } from "node:fs/promises";

import { publishOutput } from "@pptxbench/core";

import { compareGroups } from "./compute.ts";
import { readInput } from "./input.ts";
import { validateOutput, writeOutput } from "./output/index.ts";

export { readInput } from "./input.ts";
export { compareFrame as comparePage, comparePixels } from "@pptxbench/core";
export { compareGroups } from "./compute.ts";
export { drawComparison } from "./figure.ts";
export { validateOutput } from "./output/index.ts";

/** Score one sample and publish its validated offline output package. */
export async function compare(
  inputDirectory: string,
  outputDirectory: string,
): Promise<void> {
  await publishOutput(inputDirectory, outputDirectory, async (staging) => {
    const input = await readInput(inputDirectory);
    const version = await benchmarkVersion();
    await writeOutput(staging, input, compareGroups(input), version);
    await validateOutput(staging);
  });
}

async function benchmarkVersion(): Promise<string> {
  const { version } = JSON.parse(
    await readFile(new URL("../package.json", import.meta.url), "utf8"),
  ) as { version: string };
  return version;
}
