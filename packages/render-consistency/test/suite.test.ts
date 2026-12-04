import assert from "node:assert/strict";
import { mkdir, mkdtemp, readFile, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import path from "node:path";
import { test } from "node:test";

import { compareSuite } from "@pptxbench/render-consistency";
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
