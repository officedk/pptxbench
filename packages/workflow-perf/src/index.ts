import { writeFile } from "node:fs/promises";
import path from "node:path";

import { publishOutput } from "@pptxbench/core";

import { score, type WorkflowReport } from "./compute.ts";
import { readInput } from "./input.ts";

export type { WorkflowReport } from "./compute.ts";
export type { WorkflowInput } from "./input.ts";

/** Score the formal runs from case.json and publish the offline output package. */
export async function compare(
  inputDirectory: string,
  outputDirectory: string,
): Promise<WorkflowReport> {
  let report: WorkflowReport | undefined;
  await publishOutput(
    inputDirectory,
    outputDirectory,
    async (staging, source) => {
      const { input, inputSha256 } = await readInput(source);
      report = score(input, inputSha256);
      await writeFile(
        path.join(staging, "report.json"),
        JSON.stringify(report, null, 2) + "\n",
      );
    },
  );
  return report!;
}
