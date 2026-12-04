import { mkdir, readFile, writeFile, lstat, realpath } from "node:fs/promises";
import path from "node:path";

import { inspectPng, tileGrid } from "@pptxbench/core";

import { compareGroups } from "../compute.ts";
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
  const pairs = compareGroups(input);
  const report: Report = {
    benchmarkVersion: version,
    metric: { id: "top-tile-mean-max-rgb", ...tileGrid(input.size) },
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
  for (const { pages, ...pair } of pairs) {
    const a = input.groups.findIndex((g) => g.id === pair.left),
      b = input.groups.findIndex((g) => g.id === pair.right);
    const left = input.groups[a]!,
      right = input.groups[b]!;
    const entries = await mapPages(
      pages,
      async ({ differences, ...result }) => {
        const { page } = result;
        const l = left.images.get(page),
          r = right.images.get(page);
        if (l?.status !== "ok" || r?.status !== "ok")
          throw new Error("Missing pixels for measured slide " + page);
        const figure = figureAsset(a, b, page);
        await save(
          figure,
          await drawComparison({
            sample: input.sample,
            ...result,
            size: input.size,
            differences,
            left: { label: groupLabel(left), rgb: l.rgb },
            right: { label: groupLabel(right), rgb: r.rgb },
          }),
        );
        return { ...result, figure };
      },
    );
    report.pairs.push({ ...pair, pages: entries });
  }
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
  const grid = tileGrid(report.size);
  requireRelation(
    report.metric.columns === grid.columns &&
      report.metric.rows === grid.rows &&
      report.metric.selectedCount === grid.selectedCount,
    "tile grid",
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
      let total = 0;
      let wholePageTotal = 0;
      for (const [n, result] of pair.pages.entries()) {
        requireRelation(
          result.page === shared[n] &&
            result.figure === figureAsset(i, j, result.page),
          "comparison image path",
        );
        requireRelation(
          result.selectedTiles.length === grid.selectedCount &&
            new Set(result.selectedTiles).size === grid.selectedCount &&
            result.selectedTiles.every((id) => id < grid.columns * grid.rows),
          "selected tiles",
        );
        wholePageTotal += result.wholePageDistance;
        total += result.distance;
      }
      await mapPages(pair.pages, (result) => verifyPng(result.figure, false));
      requireRelation(
        pair.distance === (shared.length ? total / shared.length : null) &&
          pair.wholePageDistance ===
            (shared.length ? wholePageTotal / shared.length : null),
        "mean distance",
      );
    }
  }
  if ((await readAsset("report.md")).toString("utf8") !== markdown(report))
    throw new Error("report.md does not match report.json or its asset links");
  return report;
}
