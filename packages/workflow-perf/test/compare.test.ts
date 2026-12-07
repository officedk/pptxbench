import assert from "node:assert/strict";
import { mkdtemp, readFile, rm, stat, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import path from "node:path";
import { test } from "node:test";

import { compare } from "@pptxbench/workflow-perf";

import { workflow, writeInput } from "./fixture.ts";

void test("scores each track, workload and startup mode using only its formal runs", async (t) => {
  const root = await mkdtemp(path.join(tmpdir(), "pptxbench-workflow-"));
  t.after(() => rm(root, { recursive: true, force: true }));
  const input = path.join(root, "input");
  const output = path.join(root, "output");
  const manifest = workflow();
  for (const track of Object.values(manifest.tracks)) {
    for (const workload of Object.values(track.workloads)) {
      for (const samples of Object.values(workload.groups["pptxdk-sdk"]!)) {
        for (const sample of samples) sample.phases.validate = 0;
      }
    }
  }
  await writeInput(input, manifest);

  const report = await compare(input, output);
  assert.deepEqual(report.environment, manifest.environment);
  const results = report.tracks["create-and-qa"]!.workloads.long!.results;
  assert.deepEqual(
    results.map(({ group, mode, sampleRuns }) => ({ group, mode, sampleRuns })),
    [
      { group: "anthropic-pptx-skill", mode: "cold", sampleRuns: 3 },
      { group: "pptxdk-sdk", mode: "cold", sampleRuns: 1 },
      { group: "pptxdk-sdk", mode: "warm", sampleRuns: 4 },
    ],
  );
  const [baseline, cold, warm] = results;
  assert.deepEqual(baseline!.totalNs, {
    p50: 200_000_000,
    p95: 380_000_000,
    mad: 100_000_000,
  });
  assert.deepEqual(cold!.totalNs, {
    p50: 125_000_000,
    p95: 125_000_000,
    mad: 0,
  });
  assert.deepEqual(warm!.totalNs, {
    p50: 50_000_000,
    p95: 94_000_000,
    mad: 20_000_000,
  });
  assert.equal(warm!.warmupRuns, 2);
  assert.equal(warm!.pagesPerSecond, 200);
  assert.equal(warm!.speedup, 4);
  assert.deepEqual(warm!.peakRssBytes, { p50: 11_500_000, max: 14_000_000 });
  assert.deepEqual(warm!.phases, {
    generate: { p50: 10_000_000, p95: 18_800_000, mad: 4_000_000, share: 0.2 },
    validate: { p50: 0, p95: 0, mad: 0, share: 0 },
    render: { p50: 15_000_000, p95: 28_200_000, mad: 6_000_000, share: 0.3 },
    inspect: { p50: 2_500_000, p95: 4_700_000, mad: 1_000_000, share: 0.05 },
  });
  assert.equal(
    report.tracks["create-and-qa"]!.workloads.small!.results[2]!.totalNs.p50,
    100_000_000,
  );
  const revised =
    report.tracks["revise-single-slide"]!.workloads.long!.results[2]!;
  assert.equal(revised.totalNs.p50, 200_000_000);
  assert.equal(revised.pagesPerSecond, 5);
  assert.equal(revised.speedup, 4);
  assert.deepEqual(
    JSON.parse(await readFile(path.join(output, "report.json"), "utf8")),
    report,
  );
  const markdown = await readFile(path.join(output, "README.md"), "utf8");
  assert.doesNotMatch(markdown, /Container image/u);
  assert.match(
    markdown,
    /\| warm\s+\| validate\s+\| 0\.00\s+\| 0\.00\s+\| 0\.00\s+\| 0\.0%\s+\|/u,
  );
  const svg = await readFile(
    path.join(output, "charts", "track-1-workload-2.svg"),
    "utf8",
  );
  assert.match(svg, /Validate[\s\S]*0\.00 ms \(0\.0%\)/u);
});

void test("rejects incomplete plans and damaged samples before publishing a report", async (t) => {
  const root = await mkdtemp(
    path.join(tmpdir(), "pptxbench-workflow-invalid-"),
  );
  t.after(() => rm(root, { recursive: true, force: true }));
  const input = path.join(root, "input");
  const output = path.join(root, "output");
  const invalid = workflow();
  const { groups, renderedPages } =
    invalid.tracks["create-and-qa"]!.workloads.long!;
  const { cold, warm } = groups["pptxdk-sdk"]!;
  const run = cold![0]!;
  const original = structuredClone(run);
  const grid = original.artifacts.pages;

  for (const [change, error] of [
    [
      () => {
        run.phases = { ...original.phases, inspect: undefined! };
      },
      /phases.*inspect/su,
    ],
    [
      () => {
        run.phases = { ...original.phases, render: 0 };
      },
      /phases.*render/su,
    ],
    [
      () => {
        run.phases = { ...original.phases, validate: -1 };
      },
      /phases.*validate/su,
    ],
    [
      () => {
        run.phases = { ...original.phases, render: 125_000_000 };
      },
      /phases.*exceed.*totalNs/su,
    ],
    [
      () => {
        run.peakRssBytes = 0;
      },
      /peakRssBytes/u,
    ],
    [
      () => {
        run.artifacts = { ...original.artifacts, slideCount: 9 };
      },
      /artifacts.*slideCount.*10/su,
    ],
    [
      () => {
        run.artifacts = { ...original.artifacts, pages: grid.slice(1) };
      },
      /artifacts.*pages.*10/su,
    ],
    [
      () => {
        run.artifacts = {
          ...original.artifacts,
          pages: [grid[1]!, ...grid.slice(1)],
        };
      },
      /artifacts.*pages.*Duplicate/su,
    ],
    [
      () => {
        run.artifacts = {
          ...original.artifacts,
          pages: [{ ...grid[0]!, page: 11 }, ...grid.slice(1)],
        };
      },
      /artifacts.*pages.*Unexpected page 11/su,
    ],
    [
      () => {
        run.artifacts = {
          ...original.artifacts,
          pages: [{ ...grid[0]!, width: 1 }, ...grid.slice(1)],
        };
      },
      /artifacts.*pages.*2000 × 1125/su,
    ],
  ] as const) {
    Object.assign(run, original);
    change();
    await writeInput(input, invalid);
    await assert.rejects(compare(input, output), error);
    await assert.rejects(stat(output), { code: "ENOENT" });
  }
  Object.assign(run, original);

  warm!.pop();
  await writeInput(input, invalid);
  await assert.rejects(compare(input, output), /warm.*Expected 4 formal runs/u);
  warm!.push(run);
  renderedPages.pop();
  await writeInput(input, invalid);
  await assert.rejects(
    compare(input, output),
    /create-and-qa.*requires rendering every slide/su,
  );
  renderedPages.push(10);
  invalid.groups["pptxdk-sdk"]!.modes.warm!.warmupRuns = 0;
  await writeInput(input, invalid);
  await assert.rejects(
    compare(input, output),
    /warmupRuns.*at least one warmup/u,
  );
  invalid.groups["pptxdk-sdk"]!.modes.warm!.warmupRuns = 2;
  invalid.baseline.group = "unknown";
  await writeInput(input, invalid);
  await assert.rejects(
    compare(input, output),
    /baseline.*declared group and mode/u,
  );
  await assert.rejects(stat(output), { code: "ENOENT" });
});

void test("publishes offline charts and tables, permits byte-identical reruns, and protects occupied destinations", async (t) => {
  const root = await mkdtemp(path.join(tmpdir(), "pptxbench-workflow-output-"));
  t.after(() => rm(root, { recursive: true, force: true }));
  const input = path.join(root, "input");
  const output = path.join(root, "output");
  await writeInput(input, workflow());
  await writeFile(path.join(input, "collection-notes.txt"), "Collection notes");

  const { inputSha256 } = await compare(input, output);
  const reportPath = path.join(output, "report.json");
  const json = await readFile(reportPath, "utf8");
  assert.match(inputSha256, /^[a-f0-9]{64}$/u);

  const readme = await readFile(path.join(output, "README.md"), "utf8");
  assert.match(
    readme,
    /Create and QA[\s\S]*Data report[\s\S]*Revise one slide/u,
  );
  assert.match(readme, /P50 \(ms\)[\s\S]*P95 \(ms\)[\s\S]*MAD \(ms\)/u);
  assert.match(readme, /generate[\s\S]*validate[\s\S]*render[\s\S]*inspect/u);
  assert.match(readme, /20\.0%/u);
  assert.ok(readme.includes(inputSha256));
  const chartLinks = [
    ...readme.matchAll(/!\[[^\]]+\]\((charts\/[a-z0-9-]+\.svg)\)/gu),
  ];
  assert.equal(chartLinks.length, 4);
  for (const [, name] of chartLinks) {
    const svg = await readFile(path.join(output, name!), "utf8");
    assert.match(svg, /<svg\b[^>]*viewBox="0 0 [1-9]\d* [1-9]\d*"/u);
    assert.match(svg, /Latency \(ms\).*Peak RSS \(MiB\)/su);
    assert.match(svg, /Anthropic &amp; PPTX.*PPTXDK &lt;SDK&gt;/su);
    assert.ok([...svg.matchAll(/<rect\b/gu)].length >= 12);
  }

  await writeFile(path.join(output, "reader-notes.txt"), "Reader notes");
  await compare(input, output);
  assert.equal(await readFile(reportPath, "utf8"), json);
  assert.equal(
    await readFile(path.join(output, "reader-notes.txt"), "utf8"),
    "Reader notes",
  );

  await writeFile(
    path.join(input, "collection-notes.txt"),
    "Updated collection notes",
  );
  await assert.rejects(
    compare(input, output),
    /Destination contains different files/u,
  );
  assert.equal(await readFile(reportPath, "utf8"), json);

  const updatedOutput = path.join(root, "updated");
  const updatedReport = await compare(input, updatedOutput);
  assert.notEqual(updatedReport.inputSha256, inputSha256);
});

void test("rejects negative timing samples and leaves no partial output", async (t) => {
  const root = await mkdtemp(
    path.join(tmpdir(), "pptxbench-workflow-invalid-timing-"),
  );
  t.after(() => rm(root, { recursive: true, force: true }));
  const input = path.join(root, "input");
  const output = path.join(root, "output");
  const manifest = workflow();
  manifest.tracks["revise-single-slide"]!.workloads.long!.groups[
    "pptxdk-sdk"
  ]!.warm![1]!.totalNs = -1;
  await writeInput(input, manifest);

  await assert.rejects(
    compare(input, output),
    /case\.json[\s\S]*revise-single-slide.*pptxdk-sdk.*warm.*totalNs/u,
  );
  await assert.rejects(stat(output), { code: "ENOENT" });
});
