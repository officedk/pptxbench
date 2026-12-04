import { readFile } from "node:fs/promises";

import { publishOutput } from "@pptxbench/core";

import { readInput } from "./input.ts";
import { writeSample } from "./output/index.ts";
import { writeSuite } from "./suite.ts";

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
  await publishOutput(
    inputDirectory,
    outputDirectory,
    async (staging, source) => {
      await writeSample(
        staging,
        await readInput(source),
        await benchmarkVersion(),
      );
    },
  );
}

/** Score the immediate sample directories of an input root. Coverage counts all
 * selected pages, including samples missing a group, and distance weights each
 * jointly valid page equally. The overview is written to README.md and report.json. */
export async function compareSuite(
  inputDirectory: string,
  outputDirectory: string,
): Promise<void> {
  await publishOutput(
    inputDirectory,
    outputDirectory,
    async (staging, source) => {
      await writeSuite(source, staging, await benchmarkVersion());
    },
  );
}

async function benchmarkVersion(): Promise<string> {
  const { version } = JSON.parse(
    await readFile(new URL("../package.json", import.meta.url), "utf8"),
  ) as { version: string };
  return version;
}
