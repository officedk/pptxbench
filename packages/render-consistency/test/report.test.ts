import assert from "node:assert/strict";
import { mkdtemp, mkdir, readFile, writeFile, rm, cp } from "node:fs/promises";
import { tmpdir } from "node:os";
import path from "node:path";
import { test } from "node:test";

import { compare, validateOutput } from "@pptxbench/render-consistency";
import sharp from "sharp";

void test("an offline output package keeps partial coverage, literal labels, original PNGs and working links", async (t) => {
  const root = await mkdtemp(path.join(tmpdir(), "pptxbench-report-"));
  t.after(() => rm(root, { recursive: true, force: true }));
  const src = path.join(root, "input"),
    out = path.join(root, "output"),
    detached = path.join(root, "detached");
  const renderer = {
    name: "WPS 演示 | [Beta] ~~test~~",
    version: "1",
  };
  await mkdir(path.join(src, "renders/a"), { recursive: true });
  await mkdir(path.join(src, "renders/b"));
  await writeFile(path.join(src, "source.pptx"), "opaque");
  await writeFile(
    path.join(src, "case.json"),
    JSON.stringify({
      case: "Test",
      pages: [1, 2, 3, 4],
      size: { width: 2, height: 2 },
      groups: {
        a: renderer,
        b: { ...renderer, name: "B" },
        c: { ...renderer, name: "C" },
      },
    }),
  );
  const png = await sharp({
    create: { width: 2, height: 2, channels: 3, background: "white" },
  })
    .png()
    .toBuffer();
  for (const p of ["a/1", "b/1", "a/2", "a/3", "a/4"])
    await writeFile(path.join(src, "renders", p + ".png"), png);
  await writeFile(path.join(src, "renders/b/3.png"), "broken");
  await writeFile(
    path.join(src, "renders/b/4.png"),
    await sharp(png).resize(1, 1).png().toBuffer(),
  );
  await compare(src, out);
  await Promise.all([compare(src, out), compare(src, out)]);
  await cp(out, detached, { recursive: true });
  await rm(src, { recursive: true });
  await writeFile(path.join(detached, "notes.txt"), "Reviewer notes");
  const report = await validateOutput(detached);
  assert.ok(!Object.hasOwn(report.groups[0]!, "capture"));
  assert.equal(report.groups[0]?.name, renderer.name);
  const pair = report.pairs[0]!;
  assert.deepEqual(pair.coverage, { compared: 1, selected: 4 });
  assert.deepEqual(report.metric, {
    id: "sppd-v1",
    columns: 2,
    rows: 2,
    weights: { fineAa: 0.15, orient: 0.45, pyramid: 0.4 },
    fgNormAlpha: 0.42,
    poolingExponent: 3,
  });
  assert.equal(pair.distance, 0);
  assert.deepEqual(pair.pages[0], {
    page: 1,
    distance: 0,
    hotspots: [],
    figure: "assets/comparisons/1-2/1.png",
  });
  assert.equal(report.pairs[1]?.distance, null);
  assert.deepEqual(
    report.groups[1]!.pages.map((x) => x.status),
    ["ok", "missing", "invalid-png", "size-mismatch"],
  );
  const original = report.groups[0]!.pages[0]!;
  assert.equal(original.status, "ok");
  if (original.status === "ok")
    assert.deepEqual(await readFile(path.join(detached, original.asset)), png);
  const md = await readFile(path.join(detached, "report.md"), "utf8");
  assert.ok(md.includes("WPS 演示 \\|"));
  assert.ok(!md.includes("~~test~~"));
  assert.ok(md.includes("0.000 (4/4)"));
  assert.ok(md.includes("0.000 (1/4)"));
  assert.ok(md.includes("— (0/4)"));
  const figure = pair.pages[0]!.figure;
  assert.ok(md.includes(figure));
  await rm(path.join(detached, figure));
  await assert.rejects(validateOutput(detached), (error) =>
    String(error).includes(figure),
  );
});
