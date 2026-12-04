import { writeFile } from "node:fs/promises";
import path from "node:path";

import {
  emptyOoxmlStructure,
  link,
  readSuiteInputTrees,
  renderMarkdown,
  suitePageMetric,
  table,
  text,
} from "@pptxbench/core";

import { retainInputFile } from "./input.ts";
import {
  deviationPt,
  distance,
  heading,
  percent,
  structureFields,
  structureLabels,
  unavailable,
} from "./markdown.ts";
import { averagePages, type Archive, type SampleReport } from "./report.ts";
import { writeSample } from "./sample.ts";

type Sample = { id: string; directory: string; report: SampleReport };

function archiveTotals(archives: readonly (Archive | null | undefined)[]) {
  const selected = archives.length;
  let available = 0;
  let passed = 0;
  let structure: Archive["structure"] = null;
  for (const archive of archives) {
    if (!archive) continue;
    available++;
    if (archive.integrity.complete) passed++;
    if (!archive.structure) continue;
    structure ??= emptyOoxmlStructure();
    for (const key of structureFields) structure[key] += archive.structure[key];
  }
  return {
    archives: { selected, available, passed, rate: passed / selected },
    structure,
  };
}

function matchTotals(
  matches: readonly ({ matched: number } | null | undefined)[],
  original: number,
) {
  const matched = matches.reduce(
    (sum, match) => sum + (match?.matched ?? 0),
    0,
  );
  return { matched, original, rate: original ? matched / original : null };
}

function geometryTotals(
  matches: readonly (
    | SampleReport["groups"][number]["shapeGeometry"]
    | undefined
  )[],
  original: number,
) {
  let withinTolerance = 0;
  let maxDeviationPt: number | null = null;
  for (const match of matches) {
    if (!match) continue;
    withinTolerance += match.withinTolerance;
    if (match.maxDeviationPt !== null)
      maxDeviationPt = Math.max(maxDeviationPt ?? 0, match.maxDeviationPt);
  }
  return {
    withinTolerance,
    original,
    rate: original ? withinTolerance / original : null,
    maxDeviationPt,
  };
}

function groupSummary(
  samples: readonly Sample[],
  id: string,
  selected: number,
  original: Archive["structure"],
) {
  const groups = samples.map(({ report }) =>
    report.groups.find((group) => group.id === id),
  );
  return {
    id,
    comparison: averagePages(
      groups.flatMap((group) => group?.comparison.pages ?? []),
      selected,
    ),
    ...archiveTotals(groups.map((group) => group?.archive)),
    paragraphMatch: matchTotals(
      groups.map((group) => group?.paragraphMatch),
      original?.textParagraphs ?? 0,
    ),
    fontMatch: matchTotals(
      groups.map((group) => group?.fontMatch),
      original?.fontSelections ?? 0,
    ),
    shapeGeometry: geometryTotals(
      groups.map((group) => group?.shapeGeometry),
      original?.locatedShapes ?? 0,
    ),
  };
}

function coverage(compared: number, selected: number) {
  return `${compared}/${selected}`;
}

/** Score with the standalone sample writer, then weight each compared slide
 * equally across the suite. Missing groups contribute uncovered selected slides. */
export async function writeSuite(
  input: string,
  output: string,
  benchmarkVersion: string,
) {
  const samples: Sample[] = [];
  const inputSha256 = await readSuiteInputTrees(
    input,
    async (id, tree) => {
      const directory = `samples/${samples.length + 1}`;
      try {
        const report = await writeSample(
          path.join(output, directory),
          tree,
          benchmarkVersion,
        );
        samples.push({ id, directory, report });
      } catch (cause) {
        throw new Error(`Failed to score sample "${id}": ${String(cause)}`, {
          cause,
        });
      }
    },
    retainInputFile,
  );
  const source = archiveTotals(samples.map(({ report }) => report.source));
  const selected = samples.reduce(
    (sum, { report }) => sum + report.pages.length,
    0,
  );
  const groupIds = [
    ...new Set(
      samples.flatMap(({ report }) => report.groups.map((group) => group.id)),
    ),
  ].sort();
  const groups = groupIds.map((id) =>
    groupSummary(samples, id, selected, source.structure),
  );
  const report = {
    benchmarkVersion,
    metric: suitePageMetric(samples.map(({ report }) => report.size)),
    inputSha256,
    source,
    groups,
    samples: samples.map(({ id, report, directory }) => ({
      id,
      sample: report.sample,
      inputSha256: report.inputSha256,
      report: directory + "/README.md",
      groups: report.groups.map(
        ({ id, comparison, fontMatch, shapeGeometry }) => ({
          id,
          fontMatch,
          shapeGeometry,
          comparison: {
            distance: comparison.distance,
            coverage: comparison.coverage,
          },
        }),
      ),
    })),
  };

  const archives = [source, ...groups];
  const markdown = renderMarkdown({
    type: "root",
    children: [
      heading("Round-trip fidelity suite", 1),
      heading("Reference render comparison", 2),
      table([
        ["Group", "Page distance", "Coverage"].map(text),
        ...groups.map(({ id, comparison }) =>
          [
            id,
            distance(comparison.distance),
            coverage(
              comparison.coverage.compared,
              comparison.coverage.selected,
            ),
          ].map(text),
        ),
      ]),
      heading("Samples", 2),
      table([
        ["Sample", ...groupIds].map(text),
        ...report.samples.map((sample, index) => [
          link(sample.sample, sample.report),
          ...groupIds.map((id) => {
            const comparison = sample.groups.find(
              (group) => group.id === id,
            )?.comparison;
            return text(
              comparison
                ? `${distance(comparison.distance)} (${coverage(comparison.coverage.compared, comparison.coverage.selected)})`
                : `${unavailable} (0/${samples[index]!.report.pages.length})`,
            );
          }),
        ]),
      ]),
      heading("OOXML structure", 2),
      table([
        ["Measure", "Original", ...groupIds].map(text),
        [
          "Available archives",
          ...archives.map(({ archives }) =>
            coverage(archives.available, archives.selected),
          ),
        ].map(text),
        [
          "Complete archives",
          ...archives.map(({ archives }) =>
            percent(archives.passed, archives.selected, archives.rate),
          ),
        ].map(text),
        ...structureFields.map((key) =>
          [
            structureLabels[key],
            ...archives.map(({ structure }) =>
              String(structure?.[key] ?? unavailable),
            ),
          ].map(text),
        ),
        [
          "Exact paragraph matches",
          unavailable,
          ...groups.map(({ paragraphMatch }) =>
            percent(
              paragraphMatch.matched,
              paragraphMatch.original,
              paragraphMatch.rate,
            ),
          ),
        ].map(text),
        [
          "Exact script font family matches",
          unavailable,
          ...groups.map(({ fontMatch }) =>
            percent(fontMatch.matched, fontMatch.original, fontMatch.rate),
          ),
        ].map(text),
        [
          "Shape boxes within 1 pt",
          unavailable,
          ...groups.map(({ shapeGeometry }) =>
            percent(
              shapeGeometry.withinTolerance,
              shapeGeometry.original,
              shapeGeometry.rate,
            ),
          ),
        ].map(text),
        [
          "Maximum shape box deviation",
          unavailable,
          ...groups.map(({ shapeGeometry }) =>
            deviationPt(shapeGeometry.maxDeviationPt),
          ),
        ].map(text),
      ]),
    ],
  });
  await writeFile(
    path.join(output, "report.json"),
    JSON.stringify(report, null, 2) + "\n",
  );
  await writeFile(path.join(output, "README.md"), markdown);
}
