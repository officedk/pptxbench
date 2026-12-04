import assert from "node:assert/strict";
import { mkdtemp, rm, stat } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { test } from "node:test";

import { collectWorkflow } from "@pptxbench/collect";
import { compare } from "@pptxbench/workflow-perf";

const environment = {
  cpu: "Example processor",
  logicalCores: 8,
  memoryBytes: 8_000_000_000,
  os: "Debian 12",
  kernel: "6.1.0",
  containerImageDigest: `sha256:${"a".repeat(64)}`,
  toolVersions: { node: "26.13.1" },
};

const versions = {
  "anthropic-pptx-skill": "e4bb5d96",
  "pptxdk-cli": "0.3.1",
  "pptxdk-sdk": "0.3.1",
};

void test("collects all workload sizes and startup modes into a scoreable input package", async (t) => {
  const root = await mkdtemp(join(tmpdir(), "pptxbench-collect-test-"));
  t.after(() => rm(root, { recursive: true, force: true }));
  const input = join(root, "input");
  const output = join(root, "output");

  await collectWorkflow(input, {
    environment,
    versions,
    async sample({ mode, pages, slideCount, warmupRuns, sampleRuns }) {
      assert.equal(warmupRuns, mode === "cold" ? 0 : 1);
      return Array.from({ length: sampleRuns }, () => ({
        totalNs: 100_000_000,
        phases: {
          generate: 30_000_000,
          validate: 10_000_000,
          render: 30_000_000,
          inspect: 10_000_000,
        },
        peakRssBytes: 4096,
        artifacts: {
          slideCount,
          pages: pages.map((page) => ({ page, width: 2000, height: 1125 })),
        },
      }));
    },
  });

  const report = await compare(input, output);
  const all = report.tracks["create-and-qa"]!.workloads;
  const single = report.tracks["revise-single-slide"]!.workloads;
  assert.deepEqual(
    Object.values(all).map(({ renderedPages }) => renderedPages.length),
    [1, 10, 50],
  );
  assert.deepEqual(
    Object.values(single).map(({ renderedPages }) => renderedPages),
    [[1], [5], [25]],
  );
  assert.deepEqual(
    all.long!.results.map(({ group, mode, sampleRuns }) => [
      group,
      mode,
      sampleRuns,
    ]),
    [
      ["anthropic-pptx-skill", "cold", 3],
      ["pptxdk-cli", "cold", 3],
      ["pptxdk-sdk", "cold", 3],
      ["pptxdk-sdk", "warm", 3],
    ],
  );
});

void test("leaves no input package when the sampler omits a formal run", async (t) => {
  const root = await mkdtemp(join(tmpdir(), "pptxbench-collect-incomplete-"));
  t.after(() => rm(root, { recursive: true, force: true }));
  const input = join(root, "input");
  await assert.rejects(
    collectWorkflow(input, {
      environment,
      versions,
      sample: () => Promise.resolve([]),
    }),
    /expected 3 formal runs, received 0/u,
  );
  await assert.rejects(stat(input), { code: "ENOENT" });
});
