import assert from "node:assert/strict";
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

import { compare, compareSuite } from "@pptxbench/render-consistency";
import sharp from "sharp";

void test("a suite compares pages equally across samples and links their offline reports", async (t) => {
  const root = await mkdtemp(path.join(tmpdir(), "pptxbench-suite-"));
  t.after(() => rm(root, { recursive: true, force: true }));
  const input = path.join(root, "input");
  const output = path.join(root, "output");
  const size = { width: 1, height: 1 };
  const white = await sharp({
    create: { ...size, channels: 3, background: "white" },
  })
    .png()
    .toBuffer();
  const black = await sharp({
    create: { ...size, channels: 3, background: "black" },
  })
    .png()
    .toBuffer();
  const a = { name: "A", version: "1" };
  const b = { name: "B", version: "1" };
  const c = { name: "C", version: "1" };
  const cases = [
    {
      id: "a-short",
      manifest: {
        case: "Short",
        pages: [{ page: 1, tags: ["text", "layout", "paint"] }],
        groups: { a, b },
      },
      renders: { a: { 1: white }, b: { 1: black } },
    },
    {
      id: "z-long",
      manifest: {
        case: "Long",
        pages: [
          { page: 1, tags: ["text", "shape"] },
          { page: 3, tags: ["layout", "image", "table"] },
          { page: 4, tags: ["text", "chart"] },
        ],
        groups: { b, a, c },
      },
      renders: {
        a: { 1: white, 3: white, 4: white },
        b: { 1: white, 3: white },
        c: { 1: white },
      },
    },
  ];
  for (const { id, manifest, renders } of cases) {
    const dir = path.join(input, id);
    await mkdir(dir, { recursive: true });
    await writeFile(path.join(dir, "source.pptx"), "opaque");
    await writeFile(
      path.join(dir, "case.json"),
      JSON.stringify({ ...manifest, size }),
    );
    for (const [group, pages] of Object.entries(renders)) {
      const captures = path.join(dir, "renders", group);
      await mkdir(captures, { recursive: true });
      for (const [page, png] of Object.entries(pages))
        await writeFile(path.join(captures, page + ".png"), png);
    }
  }

  await compareSuite(input, output);

  const report = JSON.parse(
    await readFile(path.join(output, "report.json"), "utf8"),
  );
  assert.deepEqual(report.metric, {
    id: "sppd-v1",
    columns: 1,
    rows: 1,
    weights: { fineAa: 0.15, orient: 0.45, pyramid: 0.4 },
    fgNormAlpha: 0.42,
    poolingExponent: 3,
  });
  assert.deepEqual(report.pairs[0], {
    left: "a",
    right: "b",
    distance: 1 / 3,
    coverage: { compared: 3, selected: 4 },
  });
  assert.deepEqual(report.pairs[1]?.coverage, { compared: 1, selected: 4 });
  assert.deepEqual(
    report.samples.map((sample: { id: string }) => sample.id),
    ["a-short", "z-long"],
  );
  const capabilities = report.capabilities;
  assert.deepEqual(Object.keys(capabilities), [
    "text",
    "layout",
    "shape",
    "paint",
    "image",
    "table",
    "chart",
  ]);
  assert.deepEqual(capabilities.text[0], {
    left: "a",
    right: "b",
    distance: 0.5,
    coverage: { compared: 2, selected: 3 },
  });
  assert.deepEqual(capabilities.layout[0]?.coverage, {
    compared: 2,
    selected: 2,
  });
  assert.deepEqual(capabilities.chart[0], {
    left: "a",
    right: "b",
    distance: null,
    coverage: { compared: 0, selected: 1 },
  });
  for (const tag of ["shape", "paint", "image", "table"]) {
    assert.deepEqual(capabilities[tag][0]?.coverage, {
      compared: 1,
      selected: 1,
    });
  }
  const overview = await readFile(path.join(output, "README.md"), "utf8");
  assert.ok(overview.includes("0.333 (3/4)"));
  assert.ok(overview.includes("0.500 (2/3)"));
  assert.ok(
    overview.includes("text | layout | shape | paint | image | table | chart"),
  );
  for (const sample of report.samples) {
    assert.ok(overview.includes(`[${sample.sample}](${sample.report})`));
    assert.ok(
      (await readFile(path.join(output, sample.report), "utf8")).includes(
        sample.sample,
      ),
    );
  }
});

void test("scores a suite or standalone sample idempotently and protects an occupied destination", async (t) => {
  const root = await mkdtemp(path.join(tmpdir(), "pptxbench-render-output-"));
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

  await compareSuite(input, output);
  const summary = await readFile(path.join(output, "README.md"), "utf8");
  assert.match(summary, /\[Sample A\]\(samples\/1\/report\.md\)/u);
  await compareSuite(input, output);

  await assert.rejects(
    compare(sample, output),
    /Destination contains different files/u,
  );
  assert.equal(await readFile(path.join(output, "README.md"), "utf8"), summary);

  const singleOutput = path.join(root, "single");
  await compare(sample, singleOutput);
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
    await assert.rejects(compareSuite(input, output), (thrown: unknown) => {
      assert.ok(thrown instanceof Error);
      assert.match(thrown.message, /z-invalid/u);
      assert.match(thrown.message, error);
      return true;
    });
    await assert.rejects(stat(output), { code: "ENOENT" });
  }
});
