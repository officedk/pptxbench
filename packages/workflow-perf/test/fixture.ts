import { mkdir, writeFile } from "node:fs/promises";
import path from "node:path";

import type { WorkflowInput } from "@pptxbench/workflow-perf";

export function workflow(): WorkflowInput {
  const small = {
    name: "Brief",
    slideCount: 1,
    renderedPages: [1],
    size: { width: 2000, height: 1125 },
    dpi: 150,
  };
  const long = { ...small, name: "Data report", slideCount: 10 };
  const create = { ...long, renderedPages: [1, 2, 3, 4, 5, 6, 7, 8, 9, 10] };
  const revise = { ...long, renderedPages: [5] };
  return {
    case: "Agent workflow",
    environment: {
      cpu: "Example processor",
      logicalCores: 8,
      memoryBytes: 16_000_000_000,
      os: "Debian 12.10",
      kernel: "6.1.0-32-amd64",
      containerImageDigest: "debian@sha256:" + "a".repeat(64),
      toolVersions: { node: "24.0.0", libreoffice: "24.2.7.2" },
    },
    baseline: { group: "anthropic-pptx-skill", mode: "cold" },
    groups: {
      "anthropic-pptx-skill": {
        name: "Anthropic & PPTX",
        version: "780555ba597b",
        modes: { cold: { warmupRuns: 0, sampleRuns: 3 } },
      },
      "pptxdk-sdk": {
        name: "PPTXDK <SDK>",
        version: "1.2.3",
        modes: {
          cold: { warmupRuns: 0, sampleRuns: 1 },
          warm: { warmupRuns: 2, sampleRuns: 4 },
        },
      },
    },
    tracks: {
      "create-and-qa": {
        name: "Create and QA",
        workloads: {
          small: { ...small, groups: samples(small, 2) },
          long: { ...create, groups: samples(create, 1) },
        },
      },
      "revise-single-slide": {
        name: "Revise one slide",
        workloads: {
          small: { ...small, groups: samples(small, 3) },
          long: { ...revise, groups: samples(revise, 4) },
        },
      },
    },
  };
}

function samples(
  workload: Pick<
    WorkflowInput["tracks"][string]["workloads"][string],
    "slideCount" | "size" | "renderedPages"
  >,
  scale: number,
) {
  const sample = (totalMs: number, peakRssBytes: number) => {
    const totalNs = totalMs * scale * 1_000_000;
    return {
      totalNs,
      phases: {
        generate: totalNs * 0.2,
        validate: totalNs * 0.25,
        render: totalNs * 0.3,
        inspect: totalNs * 0.05,
      },
      peakRssBytes,
      artifacts: {
        slideCount: workload.slideCount,
        pages: workload.renderedPages.map((page) => ({
          page,
          ...workload.size,
        })),
      },
    };
  };
  return {
    "anthropic-pptx-skill": {
      cold: [
        sample(400, 40_000_000),
        sample(100, 15_000_000),
        sample(200, 20_000_000),
      ],
    },
    "pptxdk-sdk": {
      cold: [sample(125, 25_000_000)],
      warm: [
        sample(40, 12_000_000),
        sample(100, 10_000_000),
        sample(20, 11_000_000),
        sample(60, 14_000_000),
      ],
    },
  };
}

export async function writeInput(
  directory: string,
  input: unknown,
): Promise<void> {
  await mkdir(directory, { recursive: true });
  await writeFile(path.join(directory, "case.json"), JSON.stringify(input));
}
