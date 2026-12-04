import { mkdir, writeFile } from "node:fs/promises";
import path from "node:path";

import {
  createFrameComparator,
  decodePng,
  drawComparison,
  matchFontSelections,
  matchParagraphs,
  matchShapeGeometry,
  probeOoxml,
  pageMetric,
  type Capture,
  type InputTree,
} from "@pptxbench/core";

import { readSample } from "./input.ts";
import { sampleMarkdown } from "./markdown.ts";
import {
  averagePages,
  type Group,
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
  const { integrity, structure, paragraphs, slideDetails } =
    await probeOoxml(source);
  const report: SampleReport = {
    benchmarkVersion,
    sample: manifest.case,
    inputSha256,
    size,
    pages,
    metric: pageMetric(size),
    referenceEngine: {
      name: referenceEngine.name,
      version: referenceEngine.version,
      note: referenceEngine.note,
      renders: [],
    },
    source: { integrity, structure },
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

  const candidates = [];
  for (const [index, [id, { failures, ...participant }]] of Object.entries(
    manifest.groups,
  ).entries()) {
    const bytes = files.get(`candidates/${id}/rebuilt.pptx`);
    const inspection = bytes ? await probeOoxml(bytes) : null;
    const group: Group = {
      id,
      ...participant,
      archive: inspection && {
        integrity: inspection.integrity,
        structure: inspection.structure,
      },
      paragraphMatch:
        paragraphs && inspection?.paragraphs
          ? matchParagraphs(paragraphs, inspection.paragraphs)
          : null,
      fontMatch:
        slideDetails && inspection?.slideDetails
          ? matchFontSelections(slideDetails, inspection.slideDetails)
          : null,
      shapeGeometry:
        slideDetails && inspection?.slideDetails
          ? matchShapeGeometry(slideDetails, inspection.slideDetails)
          : null,
      renders: [],
      comparison: { ...averagePages([], pages.length), pages: [] },
    };
    report.groups.push(group);
    candidates.push({ group, directory: String(index + 1), failures });
  }

  for (const page of pages) {
    const before = await readRender(
      "source",
      page,
      referenceEngine.failures?.find((item) => item.page === page)?.reason,
    );
    report.referenceEngine.renders.push(
      await saveRender(before, "source", page),
    );
    const compare = createFrameComparator(size);
    for (const { group, directory, failures } of candidates) {
      const after = await readRender(
        group.id,
        page,
        failures?.find((item) => item.page === page)?.reason ??
          group.conversionFailure,
      );
      group.renders.push(await saveRender(after, directory, page));
      if (before.status !== "ok" || after.status !== "ok") continue;
      const { errorMap, ...result } = compare(before.rgb, after.rgb);
      const figure = `assets/comparisons/${directory}/${page}.png`;
      await save(
        figure,
        await drawComparison({
          title: `${report.sample} — Slide ${page}`,
          size,
          errorMap,
          ...result,
          left: {
            label: `Original (${referenceEngine.name} ${referenceEngine.version})`,
            rgb: before.rgb,
          },
          right: { label: `${group.name} ${group.version}`, rgb: after.rgb },
        }),
      );
      group.comparison.pages.push({ page, ...result, figure });
    }
  }
  for (const group of report.groups) {
    const compared = group.comparison.pages;
    group.comparison = {
      ...averagePages(compared, pages.length),
      pages: compared,
    };
  }

  await save(
    "report.json",
    Buffer.from(JSON.stringify(report, null, 2) + "\n"),
  );
  await save("README.md", Buffer.from(sampleMarkdown(report)));
  return report;
}
