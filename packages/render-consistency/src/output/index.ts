import { mkdir, readFile, writeFile, lstat, realpath } from "node:fs/promises";
import path from "node:path";

import { inspectPng, pageMetric } from "@pptxbench/core";

import { compareSlide, groupPairs, summarizePages } from "../compute.ts";
import { drawComparison } from "../figure.ts";
import type { Input } from "../input.ts";
import { markdown } from "./markdown.ts";
import {
  figureAsset,
  groupLabel,
  originalAsset,
  reportSchema,
  type Report,
} from "./model.ts";

async function mapPages<Page, Result>(
  pages: readonly Page[],
  work: (page: Page, index: number) => Promise<Result>,
): Promise<Result[]> {
  const batchSize = 4;
  const values: Result[] = [];
  for (let start = 0; start < pages.length; start += batchSize) {
    // Bound concurrent raster work and drain every write before staging cleanup.
    const batch = await Promise.allSettled(
      pages
        .slice(start, start + batchSize)
        .map(async (page, offset) => work(page, start + offset)),
    );
    for (const result of batch) {
      if (result.status === "rejected") throw result.reason;
      values.push(result.value);
    }
  }
  return values;
}

/** Write and verify a new, private staging directory, retaining original PNG bytes. */
export async function writeSample(
  root: string,
  input: Input,
  version: string,
): Promise<Report> {
  const report: Report = {
    benchmarkVersion: version,
    metric: pageMetric(input.size),
    inputSha256: input.digest,
    sample: input.sample,
    size: input.size,
    pages: input.pages,
    groups: [],
    pairs: [],
  };
  if (Object.keys(input.pageTags).length) report.pageTags = input.pageTags;
  async function save(name: string, bytes: Buffer) {
    const file = path.join(root, name);
    await mkdir(path.dirname(file), { recursive: true });
    await writeFile(file, bytes);
  }
  for (const [i, { images, ...group }] of input.groups.entries()) {
    const pages: Report["groups"][number]["pages"] = [];
    for (const [page, capture] of images) {
      if (capture.status === "ok") {
        const asset = originalAsset(i, page);
        await save(asset, capture.png);
        pages.push({ page, status: "ok", asset });
      } else pages.push({ page, ...capture });
    }
    report.groups.push({ ...group, pages });
  }
  const pairs = groupPairs(input.groups);
  const pairPages: Report["pairs"][number]["pages"][] = pairs.map(() => []);
  // Release full-resolution error maps before comparing the next slide.
  for (const page of input.pages) {
    await mapPages(
      compareSlide(input.groups, pairs, page, input.size),
      async ({ pair, left, right, result: { errorMap, ...result } }) => {
        const [a, b] = pairs[pair]!;
        const figure = figureAsset(a, b, page);
        await save(
          figure,
          await drawComparison({
            sample: input.sample,
            ...result,
            size: input.size,
            errorMap,
            left: { label: groupLabel(input.groups[a]!), rgb: left },
            right: { label: groupLabel(input.groups[b]!), rgb: right },
          }),
        );
        pairPages[pair]!.push({ ...result, figure });
      },
    );
  }
  report.pairs = pairs.map(([a, b], index) => {
    const pages = pairPages[index]!;
    return {
      left: input.groups[a]!.id,
      right: input.groups[b]!.id,
      ...summarizePages(pages, input.pages.length),
      pages,
    };
  });
  await writeFile(
    path.join(root, "report.json"),
    JSON.stringify(report, null, 2) + "\n",
  );
  await writeFile(path.join(root, "report.md"), markdown(report));
  return validateOutput(root);
}

function requireRelation(valid: boolean, field: string): void {
  if (!valid) throw new Error("Inconsistent report: " + field);
}

/** Re-open the delivered files. The canonical Markdown is derived from this same
 * JSON, so verifying it checks its links without a second Markdown parser. */
export async function validateOutput(root: string): Promise<Report> {
  const base = await realpath(root);
  async function readAsset(name: string) {
    const file = path.join(base, name);
    if ((await realpath(file)) !== file || !(await lstat(file)).isFile())
      throw new Error("Expected a file inside the output package: " + name);
    return readFile(file);
  }
  const report = reportSchema.parse(
    JSON.parse((await readAsset("report.json")).toString("utf8")),
  );
  const { groups, pages, pairs } = report;
  const { columns, rows } = pageMetric(report.size);
  requireRelation(
    report.metric.columns === columns && report.metric.rows === rows,
    "page metric grid",
  );
  const selectedPages = new Set(pages);
  requireRelation(selectedPages.size === pages.length, "duplicate slide");
  requireRelation(
    Object.keys(report.pageTags ?? {}).every((page) =>
      selectedPages.has(Number(page)),
    ),
    "tags on unselected slide",
  );
  requireRelation(
    new Set(groups.map((g) => g.id)).size === groups.length,
    "duplicate group",
  );
  async function verifyPng(name: string, original: boolean) {
    try {
      const size = await inspectPng(await readAsset(name));
      if (
        original &&
        (size.width !== report.size.width || size.height !== report.size.height)
      )
        throw new Error("Unexpected original image dimensions");
    } catch (cause) {
      throw new Error("Invalid output image: " + name, { cause });
    }
  }
  for (const [i, group] of groups.entries()) {
    requireRelation(group.pages.length === pages.length, "group page count");
    await mapPages(group.pages, async (capture, j) => {
      requireRelation(capture.page === pages[j], "group slide number");
      if (capture.status === "ok") {
        requireRelation(
          capture.asset === originalAsset(i, capture.page),
          "original image path",
        );
        await verifyPng(capture.asset, true);
      }
    });
  }
  requireRelation(
    pairs.length === (groups.length * (groups.length - 1)) / 2,
    "pair count",
  );
  let k = 0;
  for (const [i, left] of groups.entries()) {
    for (let j = i + 1; j < groups.length; j++) {
      const right = groups[j]!,
        pair = pairs[k++]!;
      requireRelation(
        pair.left === left.id && pair.right === right.id,
        "pair identity",
      );
      const shared = pages.filter(
        (_, n) =>
          left.pages[n]!.status === "ok" && right.pages[n]!.status === "ok",
      );
      requireRelation(
        pair.pages.length === shared.length &&
          pair.coverage.compared === shared.length &&
          pair.coverage.selected === pages.length,
        "coverage",
      );
      for (const [n, result] of pair.pages.entries()) {
        requireRelation(
          result.page === shared[n] &&
            result.figure === figureAsset(i, j, result.page),
          "comparison image path",
        );
        requireRelation(
          result.hotspots.every(
            ({ left, top, right, bottom }) =>
              left < right &&
              top < bottom &&
              right <= report.size.width &&
              bottom <= report.size.height,
          ),
          "hotspot bounds",
        );
      }
      await mapPages(pair.pages, (result) => verifyPng(result.figure, false));
      requireRelation(
        pair.distance === summarizePages(pair.pages, pages.length).distance,
        "mean distance",
      );
    }
  }
  if ((await readAsset("report.md")).toString("utf8") !== markdown(report))
    throw new Error("report.md does not match report.json or its asset links");
  return report;
}
