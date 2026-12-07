import { workerData } from "node:worker_threads";

import { isSuite, scoreSuiteByName, type Suite } from "./score-suite.ts";

function readPayload(value: unknown): {
  readonly suite: Suite;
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
    typeof suite !== "string" ||
    !isSuite(suite) ||
    typeof directory !== "string" ||
    typeof outputDirectory !== "string"
  ) {
    throw new Error("Invalid score worker payload.");
  }
  return { suite, directory, outputDirectory };
}

const { suite, directory, outputDirectory } = readPayload(workerData);
await scoreSuiteByName(suite, directory, outputDirectory);
