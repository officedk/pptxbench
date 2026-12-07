import { compareSuite as scoreRenderConsistency } from "@pptxbench/render-consistency";
import { compareSuite as scoreRoundtripFidelity } from "@pptxbench/roundtrip-fidelity";
import { compare as scoreWorkflowPerf } from "@pptxbench/workflow-perf";

/** The scored suites and the snapshot directory contract they share. */
export const suites = [
  "render-consistency",
  "roundtrip-fidelity",
  "workflow-perf",
] as const;

export type Suite = (typeof suites)[number];

export function isSuite(value: string): value is Suite {
  return (suites as readonly string[]).includes(value);
}

const scorers: Record<
  Suite,
  (inputDirectory: string, outputDirectory: string) => Promise<unknown>
> = {
  "render-consistency": scoreRenderConsistency,
  "roundtrip-fidelity": scoreRoundtripFidelity,
  "workflow-perf": scoreWorkflowPerf,
};

/** Score one suite directly through its owning package's public library export. */
export async function scoreSuiteByName(
  suite: Suite,
  inputDirectory: string,
  outputDirectory: string,
): Promise<void> {
  await scorers[suite](inputDirectory, outputDirectory);
}
