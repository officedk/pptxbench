import assert from "node:assert/strict";
import { mkdtemp, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { test } from "node:test";
import { fileURLToPath } from "node:url";

import { compare } from "@pptxbench/workflow-perf";

void test("replays the published three-group workflow input offline", async (t) => {
  const root = await mkdtemp(join(tmpdir(), "pptxbench-workflow-published-"));
  t.after(() => rm(root, { recursive: true, force: true }));
  const input = fileURLToPath(
    new URL("../cases/agent-workflow/", import.meta.url),
  );
  const report = await compare(input, join(root, "report"));
  assert.match(report.inputSha256, /^[a-f0-9]{64}$/u);

  const create = report.tracks["create-and-qa"]!.workloads;
  const revise = report.tracks["revise-single-slide"]!.workloads;
  for (const [workload, count, revisedPage] of [
    ["brief", 1, 1],
    ["comprehensive", 10, 5],
    ["long", 50, 25],
  ] as const) {
    assert.equal(create[workload]!.slideCount, count);
    assert.equal(create[workload]!.renderedPages.length, count);
    assert.deepEqual(revise[workload]!.renderedPages, [revisedPage]);
    for (const result of [create[workload]!, revise[workload]!]) {
      assert.deepEqual(result.size, { width: 2000, height: 1125 });
      assert.equal(result.dpi, 150);
      assert.deepEqual(
        result.results.map(({ group, mode, sampleRuns, warmupRuns }) => [
          group,
          mode,
          sampleRuns,
          warmupRuns,
        ]),
        [
          ["anthropic-pptx-skill", "cold", 3, 0],
          ["pptxdk-cli", "cold", 3, 0],
          ["pptxdk-sdk", "cold", 3, 0],
          ["pptxdk-sdk", "warm", 3, 1],
        ],
      );
      const [skill, ...pptxdk] = result.results;
      assert.ok(skill!.phases.validate.p50 > 0);
      for (const { phases } of pptxdk) {
        assert.deepEqual(phases.validate, { p50: 0, p95: 0, mad: 0, share: 0 });
      }
    }
  }
});
