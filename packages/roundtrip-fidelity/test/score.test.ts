import assert from "node:assert/strict";
import { mkdtemp, readFile, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import path from "node:path";
import { test } from "node:test";

import { compare } from "@pptxbench/roundtrip-fidelity";

import { manifest, put, zipParts } from "./fixture.ts";

void test("recognizes native editable structures in an intact round trip", async (t) => {
  const root = await mkdtemp(path.join(tmpdir(), "pptxbench-roundtrip-"));
  t.after(() => rm(root, { recursive: true, force: true }));
  const input = path.join(root, "input");
  const output = path.join(root, "output");
  await put(input, "case.json", JSON.stringify(manifest));
  const archive = zipParts();
  await put(input, "source.pptx", archive);
  await put(input, "candidates/copy/rebuilt.pptx", archive);

  await compare(input, output);
  const report = JSON.parse(
    await readFile(path.join(output, "report.json"), "utf8"),
  );
  assert.deepEqual(report.source.integrity, {
    zip: true,
    contentTypes: true,
    relationships: true,
    complete: true,
    missingTargets: [],
    invalidParts: [],
  });
  assert.deepEqual(report.source.structure, {
    slides: 2,
    slideMasters: 1,
    slideLayouts: 1,
    textCharacters: 21,
    textParagraphs: 3,
    tables: 1,
    tableCells: 2,
    charts: 1,
    chartSeries: 2,
    transitionSlides: 1,
    morphSlides: 1,
    morphNamedShapes: 2,
    timingClickNodes: 1,
  });
  assert.deepEqual(report.groups[0].archive, report.source);
  assert.deepEqual(report.groups[0].paragraphMatch, {
    matched: 3,
    original: 3,
    rate: 1,
  });
});
