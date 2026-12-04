import assert from "node:assert/strict";
import { spawnSync } from "node:child_process";
import { mkdtemp, readFile, rm, stat } from "node:fs/promises";
import { tmpdir } from "node:os";
import path from "node:path";
import { test } from "node:test";
import { fileURLToPath } from "node:url";

import sharp from "sharp";

import { fixtureParts, manifest, put, zipParts } from "./fixture.ts";

const entry = import.meta.resolve("@pptxbench/roundtrip-fidelity");
const source = entry.endsWith(".ts");
const cli = fileURLToPath(new URL(source ? "./cli.ts" : "./cli.js", entry));

function run(...args: string[]) {
  return spawnSync(
    process.execPath,
    [...(source ? ["--conditions=source"] : []), cli, ...args],
    { encoding: "utf8" },
  );
}

void test("publishes a suite with page-weighted distances and complete-archive rates through the CLI", async (t) => {
  const root = await mkdtemp(path.join(tmpdir(), "pptxbench-roundtrip-suite-"));
  t.after(() => rm(root, { recursive: true, force: true }));
  const input = path.join(root, "input");
  const output = path.join(root, "output");
  const first = path.join(input, "a");
  const second = path.join(input, "b");
  const white = await sharp({
    create: { width: 2, height: 2, channels: 3, background: "#fff" },
  })
    .png()
    .toBuffer();
  const black = await sharp({
    create: { width: 2, height: 2, channels: 3, background: "#000" },
  })
    .png()
    .toBuffer();
  const original = zipParts();
  for (const dir of [first, second]) {
    await put(
      dir,
      "case.json",
      JSON.stringify({
        ...manifest,
        case: dir === first ? "A" : "B",
        groups: {
          ...manifest.groups,
          optional:
            dir === first
              ? { name: "Optional", version: "1", note: "Native resave" }
              : {
                  name: "Optional",
                  version: "1",
                  note: "Native resave",
                  conversionFailure: "No rebuilt file",
                },
        },
      }),
    );
    await put(dir, "source.pptx", original);
    await put(dir, "candidates/copy/rebuilt.pptx", original);
    for (const page of [1, 2])
      await put(dir, `renders/source/${page}.png`, white);
  }
  const partial = fixtureParts();
  partial["pkg/deck.xml"] = partial["pkg/deck.xml"]!.replace(
    "Fixture Latin",
    "Different Latin",
  );
  partial["pkg/slides/a.xml"] = partial["pkg/slides/a.xml"]!.replace(
    '<d:off x="0" y="0"/>',
    '<d:off x="25400" y="0"/>',
  );
  await put(first, "candidates/optional/rebuilt.pptx", zipParts(partial));
  await put(first, "renders/copy/1.png", black);
  for (const page of [1, 2])
    await put(second, `renders/copy/${page}.png`, white);

  const result = run("--suite", input, output);
  assert.equal(result.status, 0, result.stderr);
  const summary = await readFile(path.join(output, "report.json"), "utf8");
  const report = JSON.parse(summary);
  assert.deepEqual(report.metric, {
    id: "sppd-v1",
    columns: 2,
    rows: 2,
    weights: { fineAa: 0.15, orient: 0.45, pyramid: 0.4 },
    fgNormAlpha: 0.42,
    poolingExponent: 3,
  });
  assert.deepEqual(report.source.archives, {
    selected: 2,
    available: 2,
    passed: 2,
    rate: 1,
  });
  assert.equal(report.source.structure.slides, 4);
  const [copy, optional] = report.groups;
  assert.equal(copy.comparison.distance, 1 / 3);
  assert.deepEqual(copy.comparison.coverage, { compared: 3, selected: 4 });
  assert.equal(copy.structure.tables, 2);
  assert.equal(report.source.structure.fontSelections, 8);
  assert.equal(report.source.structure.locatedShapes, 4);
  assert.deepEqual(copy.fontMatch, { matched: 8, original: 8, rate: 1 });
  assert.deepEqual(copy.shapeGeometry, {
    withinTolerance: 4,
    original: 4,
    rate: 1,
    maxDeviationPt: 0,
  });
  assert.deepEqual(optional.fontMatch, { matched: 0, original: 8, rate: 0 });
  assert.deepEqual(optional.shapeGeometry, {
    withinTolerance: 1,
    original: 4,
    rate: 0.25,
    maxDeviationPt: 2,
  });
  assert.deepEqual(copy.paragraphMatch, { matched: 6, original: 6, rate: 1 });
  assert.deepEqual(optional.archives, {
    selected: 2,
    available: 1,
    passed: 1,
    rate: 0.5,
  });
  assert.equal(optional.structure.tables, 1);
  assert.deepEqual(optional.paragraphMatch, {
    matched: 3,
    original: 6,
    rate: 0.5,
  });
  assert.equal(optional.comparison.distance, null);
  assert.deepEqual(optional.comparison.coverage, { compared: 0, selected: 4 });

  const markdown = await readFile(path.join(output, "README.md"), "utf8");
  assert.match(markdown, /\[A\]\(samples\/1\/README\.md\)/u);
  assert.match(markdown, /1\/2 \(50\.0%\)/u);
  assert.match(
    markdown,
    /Exact script font family matches[^\n]*0\/8 \(0\.0%\)/u,
  );
  assert.match(markdown, /Shape boxes within 1 pt[^\n]*1\/4 \(25\.0%\)/u);
  assert.match(markdown, /Maximum shape box deviation[^\n]*2\.0000 pt/u);
  assert.match(markdown, /0\.3333\s*\|\s*3\/4/u);
  assert.ok(
    (
      await stat(path.join(output, "samples/1/assets/comparisons/1/1.png"))
    ).isFile(),
  );
  const retry = run("--suite", input, output);
  assert.equal(retry.status, 0, retry.stderr);
  await put(input, "environment.json", '{"host":"a"}');
  const blocked = run("--suite", input, output);
  assert.equal(blocked.status, 1, blocked.stderr);
  assert.match(blocked.stderr, /Destination contains different files/u);
  assert.equal(
    await readFile(path.join(output, "report.json"), "utf8"),
    summary,
  );
  const single = run(first, path.join(root, "single"));
  assert.equal(single.status, 0, single.stderr);
  assert.deepEqual(
    await readFile(path.join(root, "single/report.json")),
    await readFile(path.join(output, "samples/1/report.json")),
  );
});
