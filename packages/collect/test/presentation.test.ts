import assert from "node:assert/strict";
import { mkdtemp, readFile, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { test } from "node:test";

import {
  collectPresentation,
  type PresentationCase,
  type PresentationHosts,
} from "@pptxbench/collect";
import type { ExportSlidesRequest } from "@pptxbench/engine-host";
import { compare } from "@pptxbench/render-consistency";

const font = { fileName: "Audit.ttf", sha256: "a".repeat(64) };
const license = Buffer.from("An example font license");
const pptx = Buffer.from("Source presentation");
const png = Buffer.from(
  "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGP4//8/AAX+Av4N70a4AAAAAElFTkSuQmCC",
  "base64",
);

const input: PresentationCase = {
  name: "Audit deck",
  pptx,
  pages: [{ page: 3, tags: ["text", "layout"] }],
  size: { width: 1, height: 1 },
  windowsVersions: { os: "10.0.26200", powerpoint: "16.0.1", wps: "12.2.1" },
  fonts: [{ ...font, license: "OFL.txt" }],
  licenses: { "OFL.txt": license },
};

void test("collects tagged render captures from four hosts and scores the input package", async (t) => {
  const root = await mkdtemp(join(tmpdir(), "pptxbench-collect-render-"));
  t.after(() => rm(root, { recursive: true, force: true }));
  const collected = join(root, "input");
  const output = join(root, "output");
  const checked = new Set<string>();
  function exportSlides(request: ExportSlidesRequest, description: string) {
    assert.deepEqual([...checked].sort(), ["powerpoint", "wps"]);
    assert.deepEqual(request, { ...input.size, pptx, pages: [3] });
    return Promise.resolve({
      slides: [{ page: 3, png }],
      exportDescription: description,
    });
  }
  const hosts: PresentationHosts = {
    windows: {
      preflight(engine, requirements) {
        assert.deepEqual(requirements.fonts, [font]);
        checked.add(engine);
        return Promise.resolve({
          engine,
          ...requirements,
          fonts: [font],
          sessionId: 1,
          signature: "Valid",
          signer: engine,
        });
      },
      exportSlides(engine, request) {
        return exportSlides(request, `${engine} sample export`);
      },
      open: () => {
        throw new Error("Unexpected open");
      },
      saveAs: () => {
        throw new Error("Unexpected saveAs");
      },
      close: () => {
        throw new Error("Unexpected close");
      },
    },
    libreoffice: {
      version: "7.4.7.2",
      environment: { image: "mock-image" },
      exportSlides: (request) => exportSlides(request, "Loose PDF sample"),
      saveAs: () => {
        throw new Error("Unexpected saveAs");
      },
    },
    pptxdk: {
      version: "0.3.1",
      environment: { artifactSha256: "b".repeat(64) },
      exportSlides: (request) => exportSlides(request, "Direct preview sample"),
      rebuild: () => {
        throw new Error("Unexpected rebuild");
      },
    },
  };

  await collectPresentation("render-consistency", collected, input, hosts);
  await compare(collected, output);

  const report = JSON.parse(
    await readFile(join(output, "report.json"), "utf8"),
  );
  assert.deepEqual(
    report.groups.map(
      ({
        id,
        version,
        note,
      }: {
        id: string;
        version: string;
        note: string;
      }) => [id, version, note],
    ),
    [
      ["powerpoint", "16.0.1", "powerpoint sample export"],
      ["wps", "12.2.1", "wps sample export"],
      ["libreoffice", "7.4.7.2", "Loose PDF sample"],
      ["pptxdk", "0.3.1", "Direct preview sample"],
    ],
  );
  assert.deepEqual(report.pageTags, { 3: ["text", "layout"] });
  assert.equal(report.pairs.length, 6);
  for (const pair of report.pairs) {
    assert.deepEqual(pair.coverage, { compared: 1, selected: 1 });
    assert.equal(pair.distance, 0);
  }

  assert.deepEqual(await readFile(join(collected, "source.pptx")), pptx);
  assert.deepEqual(
    await readFile(join(collected, "licenses", "OFL.txt")),
    license,
  );
  const evidence = JSON.parse(
    await readFile(join(collected, "collection.json"), "utf8"),
  );
  assert.deepEqual(evidence.fonts, input.fonts);
  assert.equal(
    evidence.environments.windows.powerpoint.osVersion,
    "10.0.26200",
  );
  assert.equal(evidence.environments.libreoffice.image, "mock-image");
  assert.equal(evidence.environments.pptxdk.artifactSha256, "b".repeat(64));
});
