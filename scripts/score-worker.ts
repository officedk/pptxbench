import { workerData } from "node:worker_threads";

import { compareSuite as scoreRenderConsistency } from "@pptxbench/render-consistency";
import { compareSuite as scoreRoundtripFidelity } from "@pptxbench/roundtrip-fidelity";
import { compare as scoreWorkflowPerf } from "@pptxbench/workflow-perf";

function readPayload(value: unknown): {
  readonly suite: "render-consistency" | "roundtrip-fidelity" | "workflow-perf";
  readonly directory: string;
  readonly outputDirectory: string;
} {
  if (typeof value !== "object" || value === null) {
    throw new Error("Expected worker payload object.");
  }
  const { suite, directory, outputDirectory } = value as {
    suite?: unknown;
    directory?: unknown;
    outputDirectory?: unknown;
  };
  if (
    (suite !== "render-consistency" &&
      suite !== "roundtrip-fidelity" &&
      suite !== "workflow-perf") ||
    typeof directory !== "string" ||
    typeof outputDirectory !== "string"
  ) {
    throw new Error("Invalid score worker payload.");
  }
  return { suite, directory, outputDirectory };
}

const { suite, directory, outputDirectory } = readPayload(workerData);

if (suite === "render-consistency") {
  await scoreRenderConsistency(directory, outputDirectory);
} else if (suite === "roundtrip-fidelity") {
  await scoreRoundtripFidelity(directory, outputDirectory);
} else {
  await scoreWorkflowPerf(directory, outputDirectory);
}
