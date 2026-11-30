import { mkdir, readFile, writeFile, lstat, readdir } from "node:fs/promises";
import path from "node:path";

import sharp from "sharp";

import type { PairComparison } from "../compute.ts";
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

/** Write a new, private staging directory. Source PNGs retain their original bytes. */
export async function writeOutput(
  root: string,
  input: Input,
  pairs: PairComparison[],
  version: string,
) {
  const report: Report = {
    benchmarkVersion: version,
    inputSha256: input.digest,
    sample: input.sample,
    size: input.size,
    pages: input.pages,
    groups: [],
    pairs: [],
  };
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
    const entries: Report["pairs"][number]["pages"] = [];
    for (const { page, differences, distance } of pages) {
      const l = left.images.get(page),
        r = right.images.get(page);
      if (l?.status !== "ok" || r?.status !== "ok")
        throw new Error("Missing pixels for measured slide " + page);
      const figure = figureAsset(a, b, page);
      await save(
        figure,
        await drawComparison({
          sample: input.sample,
          page,
          size: input.size,
          differences,
          distance,
          left: { label: groupLabel(left), rgb: l.rgb },
          right: { label: groupLabel(right), rgb: r.rgb },
        }),
      );
      entries.push({ page, distance, figure });
    }
    report.pairs.push({ ...pair, pages: entries });
  }
  await writeFile(
    path.join(root, "report.json"),
    JSON.stringify(report, null, 2) + "\n",
  );
  await writeFile(path.join(root, "report.md"), markdown(report));
}

function requireRelation(valid: boolean, field: string): void {
  if (!valid) throw new Error("Inconsistent report: " + field);
}

/** Re-open the delivered files. The canonical Markdown is derived from this same
 * JSON, so verifying it checks its links without a second Markdown parser. */
export async function validateOutput(root: string): Promise<Report> {
  const report = reportSchema.parse(
    JSON.parse(await readFile(path.join(root, "report.json"), "utf8")),
  );
  const { groups, pages, pairs } = report;
  requireRelation(new Set(pages).size === pages.length, "duplicate slide");
  requireRelation(
    new Set(groups.map((g) => g.id)).size === groups.length,
    "duplicate group",
  );
  const owned = new Set(["report.md", "report.json"]);
  async function verifyPng(name: string, original: boolean) {
    owned.add(name);
    try {
      const image = sharp(await readFile(path.join(root, name)), {
        failOn: "warning",
      });
      const meta = await image.metadata();
      if (
        meta.format !== "png" ||
        (original &&
          (meta.width !== report.size.width ||
            meta.height !== report.size.height))
      )
        throw new Error("Unexpected image format or size");
      await image.raw().toBuffer();
    } catch (cause) {
      throw new Error("Invalid output image: " + name, { cause });
    }
  }
  for (const [i, group] of groups.entries()) {
    requireRelation(group.pages.length === pages.length, "group page count");
    for (const [j, capture] of group.pages.entries()) {
      requireRelation(capture.page === pages[j], "group slide number");
      if (capture.status === "ok") {
        requireRelation(
          capture.asset === originalAsset(i, capture.page),
          "original image path",
        );
        await verifyPng(capture.asset, true);
      }
    }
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
      for (const [n, result] of pair.pages.entries()) {
        requireRelation(
          result.page === shared[n] &&
            result.figure === figureAsset(i, j, result.page),
          "comparison image path",
        );
        await verifyPng(result.figure, false);
        total += result.distance;
      }
      requireRelation(
        pair.distance === (shared.length ? total / shared.length : null),
        "mean distance",
      );
    }
  }
  if (
    (await readFile(path.join(root, "report.md"), "utf8")) !== markdown(report)
  )
    throw new Error("report.md does not match report.json or its asset links");
  // Refuse to replace an existing directory containing the user's unrelated files.
  async function verifyContents(prefix: string): Promise<void> {
    for (const name of await readdir(path.join(root, prefix))) {
      const relative = path.posix.join(prefix, name),
        stat = await lstat(path.join(root, relative));
      if (
        stat.isDirectory() &&
        [...owned].some((file) => file.startsWith(relative + "/"))
      )
        await verifyContents(relative);
      else if (!stat.isFile() || !owned.has(relative))
        throw new Error("Unexpected output entry: " + relative);
    }
  }
  await verifyContents("");
  return report;
}
