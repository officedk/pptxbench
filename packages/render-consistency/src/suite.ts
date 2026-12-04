import { mkdir, writeFile } from "node:fs/promises";
import path from "node:path";

import {
  capabilityTags,
  link,
  readSuiteInputTrees,
  renderMarkdown,
  table,
  text,
  type CapabilityTag,
} from "@pptxbench/core";

import { parseInputTree, retainInputFile } from "./input.ts";
import { writeSample } from "./output/index.ts";
import { scores } from "./output/markdown.ts";
import type { Report } from "./output/model.ts";

type Pair = Report["pairs"][number];
type PairSummary = Omit<Pair, "pages">;
type Sample = { id: string; reportPath: string; report: Report };

function findPair<T extends PairSummary>(
  pairs: readonly T[],
  left: string,
  right: string,
): T | undefined {
  return pairs.find(
    (pair) =>
      (pair.left === left && pair.right === right) ||
      (pair.left === right && pair.right === left),
  );
}

function aggregate(
  samples: readonly Sample[],
  left: string,
  right: string,
  capability?: CapabilityTag,
): PairSummary {
  let selected = 0;
  let compared = 0;
  let total = 0;
  let wholePageTotal = 0;
  for (const { report } of samples) {
    const tagged = (page: number) =>
      capability === undefined || report.pageTags?.[page]?.includes(capability);
    selected += report.pages.filter(tagged).length;
    for (const page of findPair(report.pairs, left, right)?.pages ?? []) {
      if (!tagged(page.page)) continue;
      compared++;
      total += page.distance;
      wholePageTotal += page.wholePageDistance;
    }
  }
  return {
    left,
    right,
    distance: compared ? total / compared : null,
    wholePageDistance: compared ? wholePageTotal / compared : null,
    coverage: { compared, selected },
  };
}

function scoresWithCoverage(
  pair: PairSummary | undefined,
  selected: number,
): string {
  if (!pair) return `— (0/${selected})`;
  const { compared, selected: total } = pair.coverage;
  return `${scores(pair.distance, pair.wholePageDistance)} (${compared}/${total})`;
}

/** Run the same scorer used for standalone samples in a single publishing transaction. */
export async function writeSuite(
  source: string,
  staging: string,
  benchmarkVersion: string,
): Promise<void> {
  const samples: Sample[] = [];
  const inputSha256 = await readSuiteInputTrees(
    source,
    async (id, tree) => {
      const directory = `samples/${samples.length + 1}`;
      let input;
      try {
        input = await parseInputTree(tree);
      } catch (cause) {
        throw new Error(`Invalid sample "${id}": ${String(cause)}`, { cause });
      }
      const output = path.join(staging, directory);
      await mkdir(output, { recursive: true });
      const report = await writeSample(output, input, benchmarkVersion);
      samples.push({ id, reportPath: directory + "/report.md", report });
    },
    retainInputFile,
  );

  // IDs define the same group across samples, regardless of manifest order.
  const groups = [
    ...new Set(
      samples.flatMap(({ report }) => report.groups.map((group) => group.id)),
    ),
  ].sort();
  const pairs = groups.flatMap((left, index) =>
    groups.slice(index + 1).map((right) => aggregate(samples, left, right)),
  );
  const capabilityPairs = capabilityTags.map((tag) =>
    pairs.map(({ left, right }) => aggregate(samples, left, right, tag)),
  );
  const report = {
    benchmarkVersion,
    inputSha256,
    samples: samples.map(({ id, reportPath, report }) => ({
      id,
      sample: report.sample,
      inputSha256: report.inputSha256,
      report: reportPath,
      pairs: report.pairs.map(({ pages: _pages, ...pair }) => pair),
    })),
    pairs,
    capabilities: Object.fromEntries(
      capabilityTags.map((tag, index) => [tag, capabilityPairs[index]!]),
    ),
  };
  const labels = pairs.map(({ left, right }) => text(`${left} × ${right}`));
  const summary = table([
    [text("Pair"), text("Page distance / Whole page (coverage)")],
    ...pairs.map((pair, index) => [
      labels[index]!,
      text(scoresWithCoverage(pair, pair.coverage.selected)),
    ]),
  ]);
  const sampleTable = table([
    [text("Sample"), ...labels],
    ...samples.map(({ report, reportPath }) => [
      link(report.sample, reportPath),
      ...pairs.map(({ left, right }) =>
        text(
          scoresWithCoverage(
            findPair(report.pairs, left, right),
            report.pages.length,
          ),
        ),
      ),
    ]),
  ]);
  const capabilityMatrix = table([
    [text("Pair"), ...capabilityTags.map(text)],
    ...labels.map((label, index) => [
      label,
      ...capabilityPairs.map((entries) => {
        const pair = entries[index]!;
        return text(scoresWithCoverage(pair, pair.coverage.selected));
      }),
    ]),
  ]);
  const markdown = renderMarkdown({
    type: "root",
    children: [
      {
        type: "heading",
        depth: 1,
        children: [text("Rendering consistency suite")],
      },
      summary,
      { type: "heading", depth: 2, children: [text("Samples")] },
      sampleTable,
      { type: "heading", depth: 2, children: [text("Capabilities")] },
      capabilityMatrix,
    ],
  });
  await writeFile(
    path.join(staging, "report.json"),
    JSON.stringify(report, null, 2) + "\n",
  );
  await writeFile(path.join(staging, "README.md"), markdown);
}
