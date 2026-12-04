import { mkdir, writeFile } from "node:fs/promises";
import path from "node:path";

import {
  compareFrame,
  decodePng,
  drawComparison,
  matchParagraphs,
  probeOoxml,
  tileGrid,
  type Capture,
  type InputTree,
} from "@pptxbench/core";

import { readSample } from "./input.ts";
import { sampleMarkdown } from "./markdown.ts";
import {
  averagePages,
  type Group,
  type PageDistance,
  type Render,
  type SampleReport,
} from "./report.ts";

export async function writeSample(
  root: string,
  tree: InputTree,
  benchmarkVersion: string,
): Promise<SampleReport> {
  const { files, source, inputSha256, manifest, pages } = readSample(tree);
  const { referenceEngine, size } = manifest;
  const { paragraphs, ...archive } = await probeOoxml(source);
  const report: SampleReport = {
    benchmarkVersion,
    sample: manifest.case,
    inputSha256,
    size,
    pages,
    metric: { id: "top-tile-mean-max-rgb", ...tileGrid(size) },
    referenceEngine: {
      name: referenceEngine.name,
      version: referenceEngine.version,
      note: referenceEngine.note,
      renders: [],
    },
    source: archive,
    groups: [],
  };

  async function save(asset: string, bytes: Buffer) {
    const file = path.join(root, asset);
    await mkdir(path.dirname(file), { recursive: true });
    await writeFile(file, bytes);
  }

  async function readRender(
    id: string,
    page: number,
    reason?: string,
  ): Promise<Capture> {
    // A declared failure takes precedence over a capture left by an earlier run.
    if (reason !== undefined) return { status: "missing", reason };
    const png = files.get(`renders/${id}/${page}.png`);
    return png ? decodePng(png, size) : { status: "missing" };
  }

  async function saveRender(
    capture: Capture,
    directory: string,
    page: number,
  ): Promise<Render> {
    if (capture.status !== "ok") return { page, ...capture };
    const asset = `assets/renders/${directory}/${page}.png`;
    await save(asset, capture.png);
    return { page, status: "ok", asset };
  }

  const sourceFrames = new Map<number, Uint8Array>();
  for (const page of pages) {
    const frame = await readRender(
      "source",
      page,
      referenceEngine.failures?.find((item) => item.page === page)?.reason,
    );
    if (frame.status === "ok") sourceFrames.set(page, frame.rgb);
    report.referenceEngine.renders.push(
      await saveRender(frame, "source", page),
    );
  }

  for (const [index, [id, { failures, ...group }]] of Object.entries(
    manifest.groups,
  ).entries()) {
    const bytes = files.get(`candidates/${id}/rebuilt.pptx`);
    const inspection = bytes ? await probeOoxml(bytes) : null;
    const candidateArchive = inspection && {
      integrity: inspection.integrity,
      structure: inspection.structure,
    };
    const directory = String(index + 1);
    const renders: Group["renders"] = [];
    const compared: PageDistance[] = [];
    for (const page of pages) {
      const frame = await readRender(
        id,
        page,
        failures?.find((item) => item.page === page)?.reason ??
          group.conversionFailure,
      );
      renders.push(await saveRender(frame, directory, page));
      const before = sourceFrames.get(page);
      if (!before || frame.status !== "ok") continue;
      const { differences, ...result } = compareFrame(before, frame.rgb, size);
      const figure = `assets/comparisons/${directory}/${page}.png`;
      await save(
        figure,
        await drawComparison({
          title: `${report.sample} — Slide ${page}`,
          size,
          differences,
          ...result,
          left: {
            label: `Original (${referenceEngine.name} ${referenceEngine.version})`,
            rgb: before,
          },
          right: { label: `${group.name} ${group.version}`, rgb: frame.rgb },
        }),
      );
      compared.push({ page, ...result, figure });
    }
    report.groups.push({
      id,
      ...group,
      archive: candidateArchive,
      paragraphMatch:
        paragraphs && inspection?.paragraphs
          ? matchParagraphs(paragraphs, inspection.paragraphs)
          : null,
      renders,
      comparison: { ...averagePages(compared, pages.length), pages: compared },
    });
  }

  await save(
    "report.json",
    Buffer.from(JSON.stringify(report, null, 2) + "\n"),
  );
  await save("README.md", Buffer.from(sampleMarkdown(report)));
  return report;
}
