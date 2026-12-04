import assert from "node:assert/strict";
import { spawnSync } from "node:child_process";
import { mkdtemp, readFile, rm, stat, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import path from "node:path";
import { test } from "node:test";
import { fileURLToPath } from "node:url";

import type { WorkflowReport } from "@pptxbench/workflow-perf";

import { workflow, writeInput } from "./fixture.ts";

const entry = import.meta.resolve("@pptxbench/workflow-perf");
const source = entry.endsWith(".ts");
const cli = fileURLToPath(new URL(source ? "./cli.ts" : "./cli.js", entry));

function run(...args: string[]) {
  return spawnSync(
    process.execPath,
    [...(source ? ["--conditions=source"] : []), cli, ...args],
    { encoding: "utf8" },
  );
}

void test("publishes offline charts and tables and permits byte-identical reruns", async (t) => {
  const root = await mkdtemp(path.join(tmpdir(), "pptxbench-workflow-cli-"));
  t.after(() => rm(root, { recursive: true, force: true }));
  const input = path.join(root, "input");
  const output = path.join(root, "output");
  await writeInput(input, workflow());
  await writeFile(path.join(input, "collection-notes.txt"), "Collection notes");

  const first = run(input, output);
  assert.equal(first.status, 0, first.stderr);
  const reportPath = path.join(output, "report.json");
  const json = await readFile(reportPath, "utf8");
  const { inputSha256 } = JSON.parse(json) as WorkflowReport;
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
  const retry = run(input, output);
  assert.equal(retry.status, 0, retry.stderr);
  assert.equal(await readFile(reportPath, "utf8"), json);
  assert.equal(
    await readFile(path.join(output, "reader-notes.txt"), "utf8"),
    "Reader notes",
  );

  await writeFile(
    path.join(input, "collection-notes.txt"),
    "Updated collection notes",
  );
  const changed = run(input, output);
  assert.equal(changed.status, 1, changed.stderr);
  assert.match(changed.stderr, /Destination contains different files/u);
  assert.equal(await readFile(reportPath, "utf8"), json);
  const updatedOutput = path.join(root, "updated");
  const updated = run(input, updatedOutput);
  assert.equal(updated.status, 0, updated.stderr);
  const updatedReport = JSON.parse(
    await readFile(path.join(updatedOutput, "report.json"), "utf8"),
  ) as WorkflowReport;
  assert.notEqual(updatedReport.inputSha256, inputSha256);
});

void test("reports bad arguments and invalid workload samples with distinct exit statuses", async (t) => {
  const missing = run();
  assert.equal(missing.status, 2, missing.stderr);
  assert.match(missing.stderr, /Usage: compare <input-dir> <output-dir>/u);

  const root = await mkdtemp(
    path.join(tmpdir(), "pptxbench-workflow-cli-invalid-"),
  );
  t.after(() => rm(root, { recursive: true, force: true }));
  const input = path.join(root, "input");
  const output = path.join(root, "output");
  const manifest = workflow();
  manifest.tracks["revise-single-slide"]!.workloads.long!.groups[
    "pptxdk-sdk"
  ]!.warm![1]!.totalNs = -1;
  await writeInput(input, manifest);

  const invalid = run(input, output);
  assert.equal(invalid.status, 1, invalid.stderr);
  assert.match(
    invalid.stderr,
    /case\.json[\s\S]*revise-single-slide.*pptxdk-sdk.*warm.*totalNs/u,
  );
  await assert.rejects(stat(output), { code: "ENOENT" });
});
