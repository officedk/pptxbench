import { readFile } from "node:fs/promises";

import { publishOutput, readInputTree } from "@pptxbench/core";

import { retainInputFile } from "./input.ts";
import { writeSample } from "./sample.ts";
import { writeSuite } from "./suite.ts";

/** Score one sample and atomically publish the offline report and comparison images. */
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
        await readInputTree(source, retainInputFile),
        await benchmarkVersion(),
      );
    },
  );
}

/** Score a suite of immediate sample directories and publish per-sample and aggregate reports. */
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
