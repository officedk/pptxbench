import { existsSync } from "node:fs";
import { mkdir, rm, writeFile } from "node:fs/promises";
import { join } from "node:path";

import type { WorkflowInput } from "@pptxbench/workflow-perf";

const tracks = {
  "create-and-qa": "Create and QA",
  "revise-single-slide": "Revise one slide",
} as const;

const workloads = {
  brief: { name: "One-page brief", slideCount: 1 },
  comprehensive: { name: "Ten-page operations review", slideCount: 10 },
  long: { name: "Fifty-page data report", slideCount: 50 },
} as const;

const cold = { warmupRuns: 0, sampleRuns: 3 };
const groups = {
  "anthropic-pptx-skill": {
    name: "Anthropic PPTX Skill",
    modes: { cold },
  },
  "ppt-master": { name: "PPT Master", modes: { cold } },
  "pptxdk-cli": { name: "pptxdk CLI", modes: { cold } },
  "pptxdk-sdk": {
    name: "pptxdk SDK",
    modes: { cold, warm: { warmupRuns: 1, sampleRuns: 3 } },
  },
} as const;

type Group = keyof typeof groups;
type Track = keyof typeof tracks;
type Workload = keyof typeof workloads;
type WorkloadInput = WorkflowInput["tracks"][string]["workloads"][string];
type WorkflowMode = keyof WorkflowInput["groups"][string]["modes"];
export type WorkflowSample = NonNullable<
  WorkloadInput["groups"][string][WorkflowMode]
>[number];

export type WorkflowRun = {
  group: Group;
  track: Track;
  workload: Workload;
  mode: WorkflowMode;
  slideCount: number;
  pages: readonly number[];
  warmupRuns: number;
  sampleRuns: number;
};

type WorkflowCollector = {
  environment: WorkflowInput["environment"];
  versions: Record<Group, string>;
  /** Execute the batch serially, discarding warmups. A warm batch uses one worker. */
  sample: (run: WorkflowRun) => Promise<WorkflowSample[]>;
};

export const workflowDpi = 150;
export const workflowSize = { width: 2000, height: 1125 } as const;

/** Collect all workload and startup combinations before creating the input package. */
export async function collectWorkflow(
  outputDirectory: string,
  { environment, versions, sample }: WorkflowCollector,
): Promise<void> {
  if (existsSync(outputDirectory))
    throw new Error(`Output already exists: ${outputDirectory}`);

  const input: WorkflowInput = {
    case: "Agent presentation workflow",
    environment,
    baseline: { group: "anthropic-pptx-skill", mode: "cold" },
    groups: {
      "anthropic-pptx-skill": {
        ...groups["anthropic-pptx-skill"],
        version: versions["anthropic-pptx-skill"],
      },
      "ppt-master": {
        ...groups["ppt-master"],
        version: versions["ppt-master"],
      },
      "pptxdk-cli": {
        ...groups["pptxdk-cli"],
        version: versions["pptxdk-cli"],
      },
      "pptxdk-sdk": {
        ...groups["pptxdk-sdk"],
        version: versions["pptxdk-sdk"],
      },
    },
    tracks: {},
  };

  for (const track of Object.keys(tracks) as Track[]) {
    const workloadInputs: Record<string, WorkloadInput> = {};
    input.tracks[track] = { name: tracks[track], workloads: workloadInputs };
    for (const workload of Object.keys(workloads) as Workload[]) {
      const { name, slideCount } = workloads[workload];
      const pages =
        track === "create-and-qa"
          ? Array.from({ length: slideCount }, (_, index) => index + 1)
          : [Math.ceil(slideCount / 2)];
      const samples: WorkloadInput["groups"] = {};
      for (const group of Object.keys(groups) as Group[]) {
        const byMode: WorkloadInput["groups"][string] = {};
        samples[group] = byMode;
        for (const [mode, plan] of Object.entries(input.groups[group]!.modes)) {
          const collected = await sample({
            group,
            track,
            workload,
            mode: mode as WorkflowMode,
            slideCount,
            pages,
            ...plan,
          });
          if (collected.length !== plan.sampleRuns) {
            throw new Error(
              `${track}/${workload} ${group} ${mode}: expected ${plan.sampleRuns} formal runs, received ${collected.length}`,
            );
          }
          byMode[mode as WorkflowMode] = collected;
        }
      }
      workloadInputs[workload] = {
        name,
        slideCount,
        renderedPages: pages,
        size: workflowSize,
        dpi: workflowDpi,
        groups: samples,
      };
    }
  }

  await mkdir(outputDirectory);
  try {
    await writeFile(
      join(outputDirectory, "case.json"),
      JSON.stringify(input, null, 2) + "\n",
      { flag: "wx" },
    );
  } catch (error) {
    await rm(outputDirectory, { recursive: true, force: true });
    throw error;
  }
}
