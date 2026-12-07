import assert from "node:assert/strict";
import { execFileSync, spawnSync } from "node:child_process";
import { mkdir, mkdtemp, rm, stat, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { delimiter, join } from "node:path";
import { test } from "node:test";
import { fileURLToPath } from "node:url";

import { collectWorkflow, type WorkflowRun } from "@pptxbench/collect";
import { compare } from "@pptxbench/workflow-perf";

import { skillSummary, verifySummary } from "../scripts/inspection.ts";
import { createProject } from "../scripts/project.ts";

const environment = {
  cpu: "Example processor",
  logicalCores: 8,
  memoryBytes: 8_000_000_000,
  os: "Debian 12",
  kernel: "6.1.0",
  toolVersions: { node: "26.13.1" },
};

const versions = {
  "anthropic-pptx-skill": "e4bb5d96",
  "ppt-master": "v6.10.1",
  "pptxdk-cli": "0.3.1",
  "pptxdk-sdk": "0.3.1",
};

const skillMarkdown = `<!-- Slide number: 1 -->
Relay 01 - Operations brief
Operations update.
Observed availability is 45 percent in the northern sector.

| Sector | Observed | Target |
| --- | --- | --- |
| North | 45 | 64 |
| East | 56 | 69 |
| South | 67 | 74 |
| West | 78 | 79 |

### Chart 1

| Category | Observed | Target |
| --- | --- | --- |
| North | 45 | 64 |
| East | 56 | 69 |
| South | 67 | 74 |
| West | 78 | 79 |
`;

async function sampleWorkflow(run: WorkflowRun, markdown: string) {
  const {
    group,
    mode,
    track,
    workload,
    pages,
    slideCount,
    warmupRuns,
    sampleRuns,
  } = run;
  assert.equal(warmupRuns, mode === "cold" ? 0 : 1);
  if (
    group === "anthropic-pptx-skill" &&
    track === "create-and-qa" &&
    workload === "brief"
  ) {
    verifySummary(createProject(run).pages, skillSummary(markdown));
  }
  return Array.from({ length: sampleRuns }, () => ({
    totalNs: 100_000_000,
    phases: {
      generate: 30_000_000,
      validate:
        group === "anthropic-pptx-skill" || group === "ppt-master"
          ? 10_000_000
          : 0,
      render: 30_000_000,
      inspect: 10_000_000,
    },
    peakRssBytes: 4096,
    artifacts: {
      slideCount,
      pages: pages.map((page) => ({ page, width: 2000, height: 1125 })),
    },
  }));
}

void test("rejects an output directory that already exists", async (t) => {
  const output = await mkdtemp(join(tmpdir(), "pptxbench-collect-existing-"));
  t.after(() => rm(output, { recursive: true, force: true }));
  const cli = fileURLToPath(
    new URL("../scripts/collect-workflow.ts", import.meta.url),
  );
  const result = spawnSync(
    process.execPath,
    [...process.execArgv, cli, "--pptxdk", "pptxdk.tgz", "--output", output],
    { encoding: "utf8" },
  );
  assert.equal(result.status, 1, result.stderr);
  assert.ok(
    result.stderr.includes(`Output already exists: ${output}`),
    result.stderr || result.stdout,
  );
});

void test("rejects non-tarball SDK inputs before starting collection", async (t) => {
  const root = await mkdtemp(join(tmpdir(), "pptxbench-collect-artifact-"));
  t.after(() => rm(root, { recursive: true, force: true }));
  const directory = join(root, "sdk-directory.tgz");
  const file = join(root, "sdk.zip");
  await mkdir(directory);
  await writeFile(file, "Not a .tgz archive");

  for (const artifact of [directory, file]) {
    for (const [script, args] of [
      ["collect-workflow.ts", []],
      [
        "collect-presentation.ts",
        [
          "--benchmark",
          "render-consistency",
          "--case",
          join(root, "unused-plan.json"),
          "--libreoffice-image",
          "unused-image",
          "--engine-host",
          root,
        ],
      ],
    ] as const) {
      const cli = fileURLToPath(
        new URL(`../scripts/${script}`, import.meta.url),
      );
      const output = join(root, "input");
      const result = spawnSync(
        process.execPath,
        [
          ...process.execArgv,
          cli,
          "--pptxdk",
          artifact,
          "--output",
          output,
          ...args,
        ],
        { encoding: "utf8" },
      );
      assert.equal(result.status, 1, result.stderr);
      assert.match(result.stderr, /Expected a \.tgz artifact:/u);
      await assert.rejects(stat(output), { code: "ENOENT" });
    }
  }
});

void test("passes the original SDK archive to the workflow container build", async (t) => {
  const root = await mkdtemp(join(tmpdir(), "pptxbench-collect-tarball-"));
  t.after(() => rm(root, { recursive: true, force: true }));
  const pkg = join(root, "package");
  const bin = join(root, "bin");
  await mkdir(pkg);
  await mkdir(bin);
  await writeFile(
    join(pkg, "package.json"),
    JSON.stringify({ name: "@officedk/pptxdk", version: "0.0.1" }),
  );
  const archive = join(root, "example-sdk.tgz");
  execFileSync("tar", ["-czf", archive, "-C", root, "package"]);

  await writeFile(
    join(bin, "docker"),
    `#!/usr/bin/env node
const { readFileSync } = require("node:fs");
const { join } = require("node:path");
if (process.argv[2] === "build") {
  const staged = readFileSync(join(process.argv.at(-1), "artifacts", "pptxdk.tgz"));
  const original = readFileSync(${JSON.stringify(archive)});
  if (!staged.equals(original)) throw new Error("Expected the original SDK archive");
  console.error("SDK archive received by Docker");
  process.exitCode = 73;
}
`,
    { mode: 0o755 },
  );
  const cli = fileURLToPath(
    new URL("../scripts/collect-workflow.ts", import.meta.url),
  );
  const output = join(root, "input");
  const result = spawnSync(
    process.execPath,
    [
      ...process.execArgv,
      cli,
      "--pptxdk",
      archive,
      "--output",
      output,
      "--base-image",
      "unused-image",
    ],
    {
      encoding: "utf8",
      env: { ...process.env, PATH: bin + delimiter + process.env.PATH },
    },
  );
  assert.equal(result.status, 1, result.stderr);
  assert.match(result.stderr, /SDK archive received by Docker/u);
  await assert.rejects(stat(output), { code: "ENOENT" });
});

void test("collects all workload sizes and startup modes into a scoreable input package", async (t) => {
  const root = await mkdtemp(join(tmpdir(), "pptxbench-collect-test-"));
  t.after(() => rm(root, { recursive: true, force: true }));
  const input = join(root, "input");
  const output = join(root, "output");

  await collectWorkflow(input, {
    environment,
    versions,
    sample: (run) => sampleWorkflow(run, skillMarkdown),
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
      ["ppt-master", "cold", 3],
      ["pptxdk-cli", "cold", 3],
      ["pptxdk-sdk", "cold", 3],
      ["pptxdk-sdk", "warm", 3],
    ],
  );
  for (const workloads of [all, single]) {
    for (const { results } of Object.values(workloads)) {
      assert.deepEqual(
        results.map(({ phases }) => phases.validate.p50),
        [10_000_000, 10_000_000, 0, 0, 0],
      );
    }
  }
});

void test("leaves no input package when shared content inspection rejects a table header", async (t) => {
  const root = await mkdtemp(
    join(tmpdir(), "pptxbench-collect-invalid-table-"),
  );
  t.after(() => rm(root, { recursive: true, force: true }));
  const input = join(root, "input");
  const markdown = skillMarkdown.replace("| Sector |", "| Wrong |");
  await assert.rejects(
    collectWorkflow(input, {
      environment,
      versions,
      sample: (run) => sampleWorkflow(run, markdown),
    }),
    /Unexpected native table on slide 1: .*"Wrong"/u,
  );
  await assert.rejects(stat(input), { code: "ENOENT" });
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
