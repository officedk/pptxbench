import assert from "node:assert/strict";
import { spawnSync } from "node:child_process";
import {
  mkdir,
  mkdtemp,
  readFile,
  rm,
  stat,
  writeFile,
} from "node:fs/promises";
import { tmpdir } from "node:os";
import path from "node:path";
import { test } from "node:test";
import { fileURLToPath } from "node:url";

const entry = import.meta.resolve("@pptxbench/render-consistency");
const source = entry.endsWith(".ts");
const cli = fileURLToPath(new URL(source ? "./cli.ts" : "./cli.js", entry));

function run(...args: string[]) {
  return spawnSync(
    process.execPath,
    [...(source ? ["--conditions=source"] : []), cli, ...args],
    { encoding: "utf8" },
  );
}

void test("the CLI scores a suite or a standalone sample and protects an occupied destination", async (t) => {
  const root = await mkdtemp(path.join(tmpdir(), "pptxbench-cli-"));
  t.after(() => rm(root, { recursive: true, force: true }));
  const input = path.join(root, "input");
  const sample = path.join(input, "case-a");
  const output = path.join(root, "output");
  await mkdir(sample, { recursive: true });
  await writeFile(path.join(sample, "source.pptx"), "opaque");
  await writeFile(
    path.join(sample, "case.json"),
    JSON.stringify({
      case: "Sample A",
      size: { width: 1, height: 1 },
      pages: [1],
      groups: {
        a: { name: "A", version: "1" },
        b: { name: "B", version: "1" },
      },
    }),
  );

  const suite = run("--suite", input, output);
  assert.equal(suite.status, 0, suite.stderr);
  const summary = await readFile(path.join(output, "README.md"), "utf8");
  assert.match(summary, /\[Sample A\]\(samples\/1\/report\.md\)/u);
  const retry = run("--suite", input, output);
  assert.equal(retry.status, 0, retry.stderr);

  const blocked = run(sample, output);
  assert.equal(blocked.status, 1, blocked.stderr);
  assert.match(blocked.stderr, /Destination contains different files/u);
  assert.equal(await readFile(path.join(output, "README.md"), "utf8"), summary);
  const singleOutput = path.join(root, "single");
  const single = run(sample, singleOutput);
  assert.equal(single.status, 0, single.stderr);
  const suiteReport = JSON.parse(
    await readFile(path.join(output, "report.json"), "utf8"),
  );
  const report = JSON.parse(
    await readFile(path.join(singleOutput, "report.json"), "utf8"),
  );
  assert.equal(suiteReport.metric.id, "sppd-v1");
  assert.deepEqual(report.metric, suiteReport.metric);
  assert.deepEqual(report.pairs[0], {
    left: "a",
    right: "b",
    distance: null,
    coverage: { compared: 0, selected: 1 },
    pages: [],
  });
});

void test("invalid sample manifests identify the rejected field and leave no partial suite", async (t) => {
  const root = await mkdtemp(path.join(tmpdir(), "pptxbench-invalid-"));
  t.after(() => rm(root, { recursive: true, force: true }));
  const input = path.join(root, "input");
  const output = path.join(root, "output");
  const valid = path.join(input, "a-valid");
  const blocked = path.join(input, "z-invalid");
  const a = { name: "A", version: "1" };
  const groups = { a, b: { name: "B", version: "1" } };
  const base = { case: "Sample", size: { width: 1, height: 1 }, pages: [1] };
  for (const sample of [valid, blocked]) {
    await mkdir(sample, { recursive: true });
    await writeFile(path.join(sample, "source.pptx"), "opaque");
  }
  await writeFile(
    path.join(valid, "case.json"),
    JSON.stringify({ ...base, groups }),
  );
  const cases = [
    {
      manifest: { ...base, groups, pages: [1, { page: 1 }] },
      error: /Duplicate slide number/u,
    },
    {
      manifest: { ...base, groups, pages: [{ page: 1, tags: ["audio"] }] },
      error: /"tags"[\s\S]*Invalid option/u,
    },
    {
      manifest: { ...base, groups: { a } },
      error: /Expected at least two groups/u,
    },
    {
      manifest: { ...base, renderers: groups },
      error: /Unrecognized key.*renderers/u,
    },
  ];
  for (const { manifest, error } of cases) {
    await writeFile(path.join(blocked, "case.json"), JSON.stringify(manifest));
    const result = run("--suite", input, output);
    assert.equal(result.status, 1, result.stderr);
    assert.match(result.stderr, /z-invalid/u);
    assert.match(result.stderr, error);
    await assert.rejects(stat(output), { code: "ENOENT" });
  }
});
