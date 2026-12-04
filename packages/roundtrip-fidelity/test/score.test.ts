import assert from "node:assert/strict";
import { mkdtemp, readFile, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import path from "node:path";
import { test } from "node:test";

import { probeOoxml } from "@pptxbench/core";
import { compare } from "@pptxbench/roundtrip-fidelity";
import sharp from "sharp";

import { fixtureParts, manifest, put, zipParts } from "./fixture.ts";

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
    timingClickNodes: 3,
    fontSelections: 4,
    locatedShapes: 2,
  });
  assert.deepEqual(report.groups[0].archive, report.source);
  assert.deepEqual(report.groups[0].paragraphMatch, {
    matched: 3,
    original: 3,
    rate: 1,
  });
  assert.deepEqual(report.groups[0].fontMatch, {
    matched: 4,
    original: 4,
    rate: 1,
  });
  assert.deepEqual(report.groups[0].shapeGeometry, {
    withinTolerance: 2,
    original: 2,
    rate: 1,
    maxDeviationPt: 0,
  });
  const markdown = await readFile(path.join(output, "README.md"), "utf8");
  assert.match(
    markdown,
    /Exact script font family matches[^\n]*4\/4 \(100\.0%\)/u,
  );
  assert.match(markdown, /Shape boxes within 1 pt[^\n]*2\/2 \(100\.0%\)/u);
  assert.match(markdown, /Maximum shape box deviation[^\n]*0\.0000 pt/u);
});

void test("compares reference-engine exports without scoring missing pages", async (t) => {
  const root = await mkdtemp(
    path.join(tmpdir(), "pptxbench-roundtrip-captures-"),
  );
  t.after(() => rm(root, { recursive: true, force: true }));
  const input = path.join(root, "input");
  const output = path.join(root, "output");
  await put(
    input,
    "case.json",
    JSON.stringify({
      ...manifest,
      referenceEngine: {
        ...manifest.referenceEngine,
        failures: [{ page: 2, reason: "Slide.Export timed out" }],
      },
      groups: {
        copy: manifest.groups.copy,
        failed: {
          name: "Failed conversion",
          version: "1",
          note: "Save as PPTX",
          conversionFailure: "Converter rejected this document",
        },
      },
    }),
  );
  const archive = zipParts();
  await put(input, "source.pptx", archive);
  await put(input, "candidates/copy/rebuilt.pptx", archive);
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
  await put(input, "renders/source/1.png", white);
  await put(input, "renders/copy/1.png", black);
  await put(input, "renders/copy/2.png", black);

  await compare(input, output);

  const report = JSON.parse(
    await readFile(path.join(output, "report.json"), "utf8"),
  );
  assert.match(report.inputSha256, /^[a-f0-9]{64}$/u);
  assert.deepEqual(report.referenceEngine.renders[1], {
    page: 2,
    status: "missing",
    reason: "Slide.Export timed out",
  });
  const [copy, failed] = report.groups;
  assert.deepEqual(copy.comparison.coverage, { compared: 1, selected: 2 });
  assert.equal(copy.comparison.distance, 1);
  assert.deepEqual(report.metric, {
    id: "sppd-v1",
    columns: 2,
    rows: 2,
    weights: { fineAa: 0.15, orient: 0.45, pyramid: 0.4 },
    fgNormAlpha: 0.42,
    poolingExponent: 3,
  });
  assert.deepEqual(copy.comparison.pages, [
    {
      page: 1,
      distance: 1,
      hotspots: [{ left: 0, top: 0, right: 2, bottom: 2 }],
      figure: "assets/comparisons/1/1.png",
    },
  ]);
  const figurePath = path.join(output, copy.comparison.pages[0].figure);
  const figure = await sharp(figurePath)
    .ensureAlpha()
    .raw()
    .toBuffer({ resolveWithObject: true });
  assert.equal(figure.info.width, 1152);
  assert.ok(figure.info.height > 2);
  let hasPanels = false;
  for (let y = 0; y < figure.info.height - 1; y++) {
    const starts = [20, 396, 772].map((x) => (y * figure.info.width + x) * 4);
    if (
      starts.every((offset, index) =>
        figure.data.subarray(offset, offset + 8).equals(
          Buffer.from(
            [
              [255, 255, 255, 255, 255, 255, 255, 255],
              [0, 0, 0, 255, 0, 0, 0, 255],
              [56, 189, 248, 255, 56, 189, 248, 255],
            ][index]!,
          ),
        ),
      )
    )
      hasPanels = true;
  }
  assert.ok(hasPanels);
  assert.deepEqual(
    await readFile(path.join(output, report.referenceEngine.renders[0].asset)),
    white,
  );
  assert.deepEqual(
    await readFile(path.join(output, copy.renders[1].asset)),
    black,
  );
  assert.equal(failed.archive, null);
  assert.equal(failed.paragraphMatch, null);
  assert.equal(failed.fontMatch, null);
  assert.equal(failed.shapeGeometry, null);
  assert.deepEqual(failed.comparison.coverage, { compared: 0, selected: 2 });
  assert.equal(failed.comparison.distance, null);
  const markdown = await readFile(path.join(output, "README.md"), "utf8");
  assert.match(markdown, /Converter rejected this document/u);
  assert.match(markdown, /Slide\.Export timed out/u);
  assert.ok(markdown.includes(copy.comparison.pages[0].figure));
  assert.match(markdown, /Timing click nodes/u);
});

void test("excludes stale PNGs for declared conversion and page export failures", async (t) => {
  const root = await mkdtemp(path.join(tmpdir(), "pptxbench-stale-captures-"));
  t.after(() => rm(root, { recursive: true, force: true }));
  const input = path.join(root, "input");
  const output = path.join(root, "output");
  const referenceReason = "Original slide export failed";
  const candidateReason = "Candidate slide export failed";
  const conversionReason = "Converter rejected the presentation";
  await put(
    input,
    "case.json",
    JSON.stringify({
      ...manifest,
      referenceEngine: {
        ...manifest.referenceEngine,
        failures: [{ page: 2, reason: referenceReason }],
      },
      groups: {
        copy: {
          ...manifest.groups.copy,
          failures: [{ page: 1, reason: candidateReason }],
        },
        failed: {
          ...manifest.groups.copy,
          conversionFailure: conversionReason,
        },
      },
    }),
  );
  const archive = zipParts();
  await put(input, "source.pptx", archive);
  await put(input, "candidates/copy/rebuilt.pptx", archive);
  const png = await sharp({
    create: { width: 2, height: 2, channels: 3, background: "#fff" },
  })
    .png()
    .toBuffer();
  for (const group of ["source", "copy", "failed"])
    for (const page of [1, 2])
      await put(input, `renders/${group}/${page}.png`, png);

  await compare(input, output);

  const report = JSON.parse(
    await readFile(path.join(output, "report.json"), "utf8"),
  );
  const [copy, failed] = report.groups;
  assert.deepEqual(report.referenceEngine.renders[1], {
    page: 2,
    status: "missing",
    reason: referenceReason,
  });
  assert.deepEqual(copy.renders[0], {
    page: 1,
    status: "missing",
    reason: candidateReason,
  });
  assert.deepEqual(failed.renders, [
    { page: 1, status: "missing", reason: conversionReason },
    { page: 2, status: "missing", reason: conversionReason },
  ]);
  for (const group of [copy, failed]) {
    assert.deepEqual(group.comparison.coverage, { compared: 0, selected: 2 });
    assert.equal(group.comparison.distance, null);
  }
});

void test("validates OPC media types with token and quoted parameters", async () => {
  const observed = [];
  for (const contentType of [
    "image/png; profile=srgb",
    "image/png ; profile=srgb; label=&quot;café \\&quot;display\\&quot;&quot;",
    "image/png?",
    "image/png; profile=",
    "image/png; label=&quot;★&quot;",
  ]) {
    const parts = fixtureParts();
    parts["[Content_Types].xml"] = parts["[Content_Types].xml"]!.replace(
      'ContentType="image/png"',
      `ContentType="${contentType}"`,
    );
    const { integrity } = await probeOoxml(zipParts(parts));
    observed.push(integrity.contentTypes);
  }
  assert.deepEqual(observed, [true, true, false, false, false]);
});

void test("reveals flattening, dangling relationships, and damaged archives independently of raster differences", async (t) => {
  const root = await mkdtemp(
    path.join(tmpdir(), "pptxbench-roundtrip-structures-"),
  );
  t.after(() => rm(root, { recursive: true, force: true }));
  const input = path.join(root, "input");
  const output = path.join(root, "output");
  const pixel = await sharp({
    create: { width: 2, height: 2, channels: 3, background: "#fff" },
  })
    .png()
    .toBuffer();
  const original = fixtureParts();
  const intact = zipParts(original);
  const flattened = { ...original };
  flattened["[Content_Types].xml"] = flattened["[Content_Types].xml"]!.replace(
    /<Override PartName="\/pkg\/charts\/a\.xml"[^>]*\/>/u,
    "",
  );
  delete flattened["pkg/charts/a.xml"];
  flattened["pkg/slides/a.xml"] = flattened["pkg/slides/a.xml"]!.replace(
    /<p:cSld>[\s\S]*<\/p:timing>/u,
    `<p:cSld><p:spTree><p:pic><p:nvPicPr><p:cNvPr id="2" name="Flattened slide"/></p:nvPicPr>
        <p:blipFill><d:blip xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:embed="r2"/></p:blipFill>
      </p:pic></p:spTree></p:cSld>`,
  );
  flattened["pkg/slides/b.xml"] = flattened["pkg/slides/b.xml"]!.replace(
    "!!Item",
    "Ordinary name",
  ).replace('<x:morph option="byObject"/>', "<p:fade/>");
  flattened["pkg/slides/_rels/a.xml.rels"] = flattened[
    "pkg/slides/_rels/a.xml.rels"
  ]!.replace(
    'chart" Target="/pkg/charts/a.xml"',
    'image" Target="../media/flat%20slide.png"',
  );

  const broken = {
    ...original,
    "pkg/slides/_rels/a.xml.rels": original[
      "pkg/slides/_rels/a.xml.rels"
    ]!.replace("../layouts/a.xml", "../layouts/Missing%20Layout.xml").replace(
      "/pkg/charts/a.xml",
      "/pkg/charts/missing.xml",
    ),
  };
  const wrongRelationshipType = {
    ...original,
    "[Content_Types].xml": original["[Content_Types].xml"]!.replace(
      "application/vnd.openxmlformats-package.relationships+xml",
      "application/xml",
    ),
  };
  const damaged = Buffer.from(intact);
  const marker = damaged.indexOf(Buffer.from("Hello"));
  assert.ok(marker > 0);
  damaged[marker] = 0x5a;

  await put(
    input,
    "case.json",
    JSON.stringify({
      ...manifest,
      groups: Object.fromEntries(
        ["flat", "broken", "types", "damaged"].map((id) => [
          id,
          { ...manifest.groups.copy, name: id },
        ]),
      ),
    }),
  );
  await put(input, "source.pptx", intact);
  for (const [id, candidate] of Object.entries({
    flat: zipParts({ ...flattened, "pkg/media/flat slide.png": pixel }),
    broken: zipParts(broken),
    types: zipParts(wrongRelationshipType),
    damaged,
  }))
    await put(input, `candidates/${id}/rebuilt.pptx`, candidate);
  await put(input, "renders/source/1.png", pixel);
  await put(input, "renders/flat/1.png", pixel);

  await compare(input, output);
  const report = JSON.parse(
    await readFile(path.join(output, "report.json"), "utf8"),
  );
  const [flat, disconnected, types, corrupt] = report.groups;
  assert.equal(flat.comparison.distance, 0);
  assert.equal(flat.archive.integrity.complete, true);
  assert.deepEqual(flat.paragraphMatch, {
    matched: 1,
    original: 3,
    rate: 1 / 3,
  });
  assert.deepEqual(flat.archive.structure, {
    slides: 2,
    slideMasters: 1,
    slideLayouts: 1,
    textCharacters: 4,
    textParagraphs: 1,
    tables: 0,
    tableCells: 0,
    charts: 0,
    chartSeries: 0,
    transitionSlides: 1,
    morphSlides: 0,
    morphNamedShapes: 0,
    timingClickNodes: 0,
    fontSelections: 1,
    locatedShapes: 1,
  });
  assert.deepEqual(disconnected.archive.integrity, {
    zip: true,
    contentTypes: true,
    relationships: false,
    complete: false,
    missingTargets: [
      {
        relationshipPart: "pkg/slides/_rels/a.xml.rels",
        id: "r1",
        target: "../layouts/Missing%20Layout.xml",
        resolvedPart: "pkg/layouts/missing layout.xml",
      },
      {
        relationshipPart: "pkg/slides/_rels/a.xml.rels",
        id: "r2",
        target: "/pkg/charts/missing.xml",
        resolvedPart: "pkg/charts/missing.xml",
      },
    ],
    invalidParts: [],
  });
  assert.equal(types.archive.integrity.zip, true);
  assert.equal(types.archive.integrity.contentTypes, false);
  assert.equal(types.archive.integrity.relationships, true);
  assert.deepEqual(types.archive.integrity.invalidParts, [
    "[Content_Types].xml",
  ]);
  assert.deepEqual(types.archive.structure, report.source.structure);
  assert.equal(corrupt.archive.integrity.zip, false);
  assert.equal(corrupt.archive.integrity.complete, false);
  assert.match(corrupt.archive.integrity.zipError, /checksum mismatch/u);
  assert.equal(corrupt.archive.structure, null);
  assert.equal(corrupt.paragraphMatch, null);
  const markdown = await readFile(path.join(output, "README.md"), "utf8");
  assert.match(markdown, /targets missing part \/pkg\/charts\/missing\.xml/u);
  assert.match(markdown, /ZIP checksum mismatch/u);
});
