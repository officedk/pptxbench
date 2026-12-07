import assert from "node:assert/strict";
import { mkdtemp, readFile, rm, stat } from "node:fs/promises";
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
import { compare as compareRoundtrip } from "@pptxbench/roundtrip-fidelity";
import { strToU8, zipSync } from "fflate";

const fontBytes = Buffer.from("abc");
const font = {
  fileName: "Audit.ttf",
  sha256: "ba7816bf8f01cfea414140de5dae2223b00361a396177a9cb410ff61f20015ad",
};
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
  fonts: [{ fileName: font.fileName, bytes: fontBytes, license: "OFL.txt" }],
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
        assert.deepEqual(requirements, {
          osVersion: input.windowsVersions.os,
          version: input.windowsVersions[engine],
          fonts: [font],
        });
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
      exportSlides: (request) => exportSlides(request, "Loose PDF sample"),
      saveAs: () => {
        throw new Error("Unexpected saveAs");
      },
    },
    pptxdk: {
      version: "0.3.1",
      exportSlides: (request) => exportSlides(request, "Direct preview sample"),
      rebuild: () => {
        throw new Error("Unexpected rebuild");
      },
    },
    pptMaster: {
      version: "v6.10.1",
      rebuild: () => {
        throw new Error("Unexpected PPT Master rebuild");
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
  await assert.rejects(stat(join(collected, "collection.json")), {
    code: "ENOENT",
  });
});

function presentation(text: string): Uint8Array {
  const p = "http://schemas.openxmlformats.org/presentationml/2006/main";
  const a = "http://schemas.openxmlformats.org/drawingml/2006/main";
  const r =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  const relationships =
    "http://schemas.openxmlformats.org/package/2006/relationships";
  return zipSync({
    "[Content_Types].xml":
      strToU8(`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
      <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
      <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
      <Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
    </Types>`),
    "_rels/.rels": strToU8(`<Relationships xmlns="${relationships}">
      <Relationship Id="rId1" Type="${r}/officeDocument" Target="ppt/presentation.xml"/>
    </Relationships>`),
    "ppt/presentation.xml":
      strToU8(`<p:presentation xmlns:p="${p}" xmlns:r="${r}">
      <p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst>
    </p:presentation>`),
    "ppt/_rels/presentation.xml.rels":
      strToU8(`<Relationships xmlns="${relationships}">
      <Relationship Id="rId1" Type="${r}/slide" Target="slides/slide1.xml"/>
    </Relationships>`),
    "ppt/slides/slide1.xml": strToU8(`<p:sld xmlns:p="${p}" xmlns:a="${a}">
      <p:cSld><p:spTree><p:sp><p:txBody><a:p><a:r><a:t>${text}</a:t></a:r></a:p>
      </p:txBody></p:sp></p:spTree></p:cSld></p:sld>`),
  });
}

void test("scores the rebuilt documents using PowerPoint captures and independent OOXML inspection", async (t) => {
  const root = await mkdtemp(join(tmpdir(), "pptxbench-collect-roundtrip-"));
  t.after(() => rm(root, { recursive: true, force: true }));
  const collected = join(root, "input");
  const output = join(root, "output");
  const source = presentation("Original");
  const candidates = {
    pptxdk: presentation("Original"),
    "ppt-master": presentation("Original"),
    libreoffice: presentation("Resaved"),
    wps: presentation("Modified"),
  };
  const rendered = new Set<Uint8Array>();
  let wpsSessionOpen = false;
  const hosts: PresentationHosts = {
    windows: {
      preflight(engine, requirements) {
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
        assert.equal(engine, "powerpoint");
        assert.equal(wpsSessionOpen, false);
        assert.deepEqual(request.pages, [1]);
        rendered.add(request.pptx);
        return Promise.resolve({
          slides: [{ page: 1, png }],
          exportDescription: "PowerPoint Slide.Export",
        });
      },
      open(engine, { pptx }) {
        assert.equal(engine, "wps");
        assert.equal(pptx, source);
        wpsSessionOpen = true;
        return Promise.resolve({ sessionId: "wps-copy", slideCount: 1 });
      },
      saveAs(engine, sessionId) {
        assert.equal(engine, "wps");
        assert.equal(sessionId, "wps-copy");
        assert.equal(wpsSessionOpen, true);
        return Promise.resolve(candidates.wps);
      },
      close(engine, sessionId) {
        assert.equal(engine, "wps");
        assert.equal(sessionId, "wps-copy");
        wpsSessionOpen = false;
        return Promise.resolve();
      },
    },
    libreoffice: {
      version: "7.4.7.2",
      exportSlides: () => {
        throw new Error("Unexpected LibreOffice rendering");
      },
      saveAs(pptx) {
        assert.equal(pptx, source);
        return Promise.resolve(candidates.libreoffice);
      },
    },
    pptxdk: {
      version: "0.3.1",
      exportSlides: () => {
        throw new Error("Unexpected SDK rendering");
      },
      rebuild(pptx) {
        assert.equal(pptx, source);
        return Promise.resolve({ pptx: candidates.pptxdk });
      },
    },
    pptMaster: {
      version: "v6.10.1",
      rebuild(pptx) {
        assert.equal(pptx, source);
        return Promise.resolve({ pptx: candidates["ppt-master"] });
      },
    },
  };

  await collectPresentation(
    "roundtrip-fidelity",
    collected,
    { ...input, pptx: source, pages: [1] },
    hosts,
  );
  await compareRoundtrip(collected, output);

  const report = JSON.parse(
    await readFile(join(output, "report.json"), "utf8"),
  );
  assert.equal(report.referenceEngine.name, "PowerPoint");
  assert.equal(report.referenceEngine.version, "16.0.1");
  assert.equal(report.source.structure.slides, 1);
  assert.equal(report.source.integrity.complete, true);
  assert.deepEqual(
    report.groups.map(
      ({
        id,
        paragraphMatch,
      }: {
        id: string;
        paragraphMatch: { matched: number };
      }) => [id, paragraphMatch.matched],
    ),
    [
      ["pptxdk", 1],
      ["ppt-master", 1],
      ["libreoffice", 0],
      ["wps", 0],
    ],
  );
  assert.equal(wpsSessionOpen, false);
  assert.deepEqual(rendered, new Set([source, ...Object.values(candidates)]));
  for (const group of report.groups) {
    assert.deepEqual(group.comparison.coverage, { compared: 1, selected: 1 });
    assert.equal(group.archive.integrity.complete, true);
    assert.deepEqual(
      await readFile(join(collected, "candidates", group.id, "rebuilt.pptx")),
      Buffer.from(candidates[group.id as keyof typeof candidates]),
    );
  }
  await assert.rejects(stat(join(collected, "collection.json")), {
    code: "ENOENT",
  });
});

void test("records a conversion failure without a candidate document and continues collection", async (t) => {
  const root = await mkdtemp(join(tmpdir(), "pptxbench-collect-failure-"));
  t.after(() => rm(root, { recursive: true, force: true }));
  const collected = join(root, "input");
  const output = join(root, "output");
  const source = presentation("Original");
  const candidates = {
    pptxdk: presentation("Original"),
    libreoffice: presentation("Resaved"),
    wps: presentation("Modified"),
  };
  const failure =
    "PPTX-to-SVG conversion failed: SvgNativeConversionError: nested clipped placeholder";
  const rendered = new Set<Uint8Array>();
  const hosts: PresentationHosts = {
    windows: {
      preflight(engine, requirements) {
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
        assert.equal(engine, "powerpoint");
        rendered.add(request.pptx);
        return Promise.resolve({
          slides: [{ page: 1, png }],
          exportDescription: "PowerPoint Slide.Export",
        });
      },
      open(engine, { pptx }) {
        assert.equal(engine, "wps");
        assert.equal(pptx, source);
        return Promise.resolve({ sessionId: "wps-copy", slideCount: 1 });
      },
      saveAs() {
        return Promise.resolve(candidates.wps);
      },
      close() {
        return Promise.resolve();
      },
    },
    libreoffice: {
      version: "7.4.7.2",
      exportSlides: () => {
        throw new Error("Unexpected LibreOffice rendering");
      },
      saveAs() {
        return Promise.resolve(candidates.libreoffice);
      },
    },
    pptxdk: {
      version: "0.3.1",
      exportSlides: () => {
        throw new Error("Unexpected SDK rendering");
      },
      rebuild() {
        return Promise.resolve({ pptx: candidates.pptxdk });
      },
    },
    pptMaster: {
      version: "v6.10.1",
      rebuild() {
        return Promise.reject(new Error(failure));
      },
    },
  };

  await collectPresentation(
    "roundtrip-fidelity",
    collected,
    { ...input, pptx: source, pages: [1] },
    hosts,
  );

  const manifest = JSON.parse(
    await readFile(join(collected, "case.json"), "utf8"),
  );
  assert.equal(manifest.groups["ppt-master"].name, "PPT Master");
  assert.equal(manifest.groups["ppt-master"].conversionFailure, failure);
  assert.deepEqual(rendered, new Set([source, ...Object.values(candidates)]));
  await assert.rejects(
    stat(join(collected, "candidates", "ppt-master", "rebuilt.pptx")),
    { code: "ENOENT" },
  );

  await compareRoundtrip(collected, output);
  const report = JSON.parse(
    await readFile(join(output, "report.json"), "utf8"),
  );
  const failed = report.groups.find(
    ({ id }: { id: string }) => id === "ppt-master",
  );
  assert.equal(failed.conversionFailure, failure);
  assert.equal(failed.archive, null);
  assert.deepEqual(failed.comparison.coverage, { compared: 0, selected: 1 });
  assert.deepEqual(
    report.groups
      .filter(({ id }: { id: string }) => id !== "ppt-master")
      .map(
        ({ comparison }: { comparison: { coverage: unknown } }) =>
          comparison.coverage,
      ),
    [
      { compared: 1, selected: 1 },
      { compared: 1, selected: 1 },
      { compared: 1, selected: 1 },
    ],
  );
});

void test("records a conversion failure for any candidate group and keeps collecting the rest", async (t) => {
  const source = presentation("Original");
  const rebuilt = {
    pptxdk: presentation("Rebuilt with pptxdk"),
    "ppt-master": presentation("Rebuilt with PPT Master"),
    libreoffice: presentation("Resaved with LibreOffice"),
    wps: presentation("Resaved with WPS"),
  };
  const candidates = ["pptxdk", "ppt-master", "libreoffice", "wps"] as const;
  const cases = [
    ["pptxdk", "throw", "pptxdk codegen crashed"],
    [
      "libreoffice",
      "empty",
      "LibreOffice Impress produced an empty presentation",
    ],
    ["wps", "empty", "WPS Presentation produced an empty presentation"],
  ] as const;

  for (const [failed, mode, failure] of cases) {
    await t.test(failed, async (t) => {
      const root = await mkdtemp(
        join(tmpdir(), `pptxbench-collect-${failed}-`),
      );
      t.after(() => rm(root, { recursive: true, force: true }));
      const collected = join(root, "input");
      const output = join(root, "output");
      const rendered = new Set<Uint8Array>();
      function candidate(id: (typeof candidates)[number]): Uint8Array {
        if (id !== failed) return rebuilt[id];
        if (mode === "empty") return new Uint8Array();
        throw new Error(failure);
      }
      const hosts: PresentationHosts = {
        windows: {
          preflight(engine, requirements) {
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
            assert.equal(engine, "powerpoint");
            rendered.add(request.pptx);
            return Promise.resolve({
              slides: [{ page: 1, png }],
              exportDescription: "PowerPoint Slide.Export",
            });
          },
          open(engine, { pptx }) {
            assert.equal(engine, "wps");
            assert.equal(pptx, source);
            return Promise.resolve({ sessionId: "wps-copy", slideCount: 1 });
          },
          saveAs() {
            return Promise.resolve(candidate("wps"));
          },
          close() {
            return Promise.resolve();
          },
        },
        libreoffice: {
          version: "7.4.7.2",
          exportSlides: () => {
            throw new Error("Unexpected LibreOffice rendering");
          },
          saveAs() {
            return Promise.resolve(candidate("libreoffice"));
          },
        },
        pptxdk: {
          version: "0.3.1",
          exportSlides: () => {
            throw new Error("Unexpected SDK rendering");
          },
          rebuild() {
            return Promise.resolve({ pptx: candidate("pptxdk") });
          },
        },
        pptMaster: {
          version: "v6.10.1",
          rebuild() {
            return Promise.resolve({ pptx: candidate("ppt-master") });
          },
        },
      };

      await collectPresentation(
        "roundtrip-fidelity",
        collected,
        { ...input, pptx: source, pages: [1] },
        hosts,
      );

      const manifest = JSON.parse(
        await readFile(join(collected, "case.json"), "utf8"),
      );
      assert.equal(manifest.groups[failed].conversionFailure, failure);
      await assert.rejects(
        stat(join(collected, "candidates", failed, "rebuilt.pptx")),
        { code: "ENOENT" },
      );
      for (const id of candidates) {
        if (id === failed) continue;
        assert.equal(manifest.groups[id].conversionFailure, undefined);
        assert.deepEqual(
          await readFile(join(collected, "candidates", id, "rebuilt.pptx")),
          Buffer.from(rebuilt[id]),
        );
      }
      assert.deepEqual(
        rendered,
        new Set([
          source,
          ...candidates.filter((id) => id !== failed).map((id) => rebuilt[id]),
        ]),
      );

      await compareRoundtrip(collected, output);
      const report = JSON.parse(
        await readFile(join(output, "report.json"), "utf8"),
      );
      for (const group of report.groups) {
        assert.deepEqual(
          group.comparison.coverage,
          group.id === failed
            ? { compared: 0, selected: 1 }
            : { compared: 1, selected: 1 },
        );
        if (group.id !== failed) assert.notEqual(group.archive, null);
      }
      const failedGroup = report.groups.find(
        ({ id }: { id: string }) => id === failed,
      );
      assert.equal(failedGroup.conversionFailure, failure);
      assert.equal(failedGroup.archive, null);
    });
  }
});
