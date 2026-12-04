import {
  link,
  renderMarkdown,
  table,
  text,
  type OoxmlStructure,
} from "@pptxbench/core";
import type { RootContent } from "mdast";

import type { Archive, Participant, Render, SampleReport } from "./report.ts";

export const structureLabels = {
  slides: "Slides",
  slideMasters: "Slide masters",
  slideLayouts: "Slide layouts",
  textCharacters: "Normalized text characters",
  textParagraphs: "Nonempty text paragraphs",
  fontSelections: "Script font selections",
  locatedShapes: "Shapes with located boxes",
  tables: "Native tables",
  tableCells: "Native table cells",
  charts: "Native charts",
  chartSeries: "Native chart data series",
  transitionSlides: "Slides with transitions",
  morphSlides: "Slides with Morph",
  morphNamedShapes: "Objects named with an !! prefix",
  timingClickNodes: "Timing click nodes",
} satisfies Record<keyof OoxmlStructure, string>;

export const structureFields = Object.keys(
  structureLabels,
) as (keyof OoxmlStructure)[];
export const unavailable = "—";

export function heading(value: string, depth: 1 | 2 | 3): RootContent {
  return { type: "heading", depth, children: [text(value)] };
}

function paragraph(value: string): RootContent {
  return { type: "paragraph", children: [text(value)] };
}

export function groupName({ name, version }: Participant) {
  return `${name} ${version}`;
}

export function distance(value: number | null) {
  return value === null ? unavailable : value.toFixed(4);
}

export function percent(
  numerator: number,
  denominator: number,
  rate: number | null,
) {
  return rate === null
    ? unavailable
    : `${numerator}/${denominator} (${(rate * 100).toFixed(1)}%)`;
}

export function deviationPt(value: number | null) {
  return value === null ? unavailable : `${value.toFixed(4)} pt`;
}

function integrity(value: boolean | undefined) {
  return value === undefined ? unavailable : value ? "Pass" : "Fail";
}

function renderCell(frame: Render) {
  switch (frame.status) {
    case "ok":
      return link("PNG", frame.asset);
    case "missing":
      return text(frame.reason ? `Missing (${frame.reason})` : "Missing");
    case "invalid-png":
      return text("Invalid PNG");
    case "size-mismatch":
      return text(
        `Unexpected size (${frame.actual.width} × ${frame.actual.height})`,
      );
  }
}

function archiveIssues(title: string, archive: Archive | null): RootContent[] {
  if (!archive) return [];
  const { zipError, missingTargets, invalidParts } = archive.integrity;
  const messages = [
    ...(zipError ? [zipError] : []),
    ...missingTargets.map(
      ({ relationshipPart, id, target }) =>
        `${relationshipPart} (${id}) targets missing part ${target}`,
    ),
    ...invalidParts.map((part) => `Invalid or missing part ${part}`),
  ];
  return messages.length ? [heading(title, 3), ...messages.map(paragraph)] : [];
}

export function sampleMarkdown(report: SampleReport) {
  const { groups, source, referenceEngine } = report;
  const labels = ["Original", ...groups.map(groupName)];
  const archives = [source, ...groups.map((group) => group.archive)];
  const children: RootContent[] = [
    heading(report.sample, 1),
    paragraph(
      `Reference engine — ${groupName(referenceEngine)} (${referenceEngine.note})`,
    ),
    heading("Reference render comparison", 2),
    table([
      ["Group", "Page distance", "Coverage"].map(text),
      ...groups.map((group) => {
        const { comparison } = group;
        const { compared, selected } = comparison.coverage;
        return [
          groupName(group),
          distance(comparison.distance),
          `${compared}/${selected}`,
        ].map(text);
      }),
    ]),
    heading("Slides and heatmaps", 2),
    table([
      [
        "Slide",
        ...labels,
        ...groups.map((group) => `${groupName(group)} heatmap`),
      ].map(text),
      ...report.pages.map((page, index) => [
        text(String(page)),
        renderCell(referenceEngine.renders[index]!),
        ...groups.map((group) => renderCell(group.renders[index]!)),
        ...groups.map((group) => {
          const result = group.comparison.pages.find(
            (candidate) => candidate.page === page,
          );
          return result
            ? link(distance(result.distance), result.figure)
            : text(unavailable);
        }),
      ]),
    ]),
    heading("OOXML structure", 2),
    table([
      ["Measure", ...labels].map(text),
      ...(
        [
          ["ZIP decompression", "zip"],
          ["Content types", "contentTypes"],
          ["Internal relationships", "relationships"],
          ["Complete archive", "complete"],
        ] as const
      ).map(([label, field]) => [
        text(label),
        ...archives.map((archive) =>
          text(integrity(archive?.integrity[field])),
        ),
      ]),
      ...structureFields.map((key) => [
        text(structureLabels[key]),
        ...archives.map((archive) =>
          text(String(archive?.structure?.[key] ?? unavailable)),
        ),
      ]),
      [
        text("Exact paragraph matches"),
        text(unavailable),
        ...groups.map(({ paragraphMatch: match }) =>
          text(
            match
              ? percent(match.matched, match.original, match.rate)
              : unavailable,
          ),
        ),
      ],
      [
        text("Exact script font family matches"),
        text(unavailable),
        ...groups.map(({ fontMatch: match }) =>
          text(
            match
              ? percent(match.matched, match.original, match.rate)
              : unavailable,
          ),
        ),
      ],
      [
        text("Shape boxes within 1 pt"),
        text(unavailable),
        ...groups.map(({ shapeGeometry: match }) =>
          text(
            match
              ? percent(match.withinTolerance, match.original, match.rate)
              : unavailable,
          ),
        ),
      ],
      [
        text("Maximum shape box deviation"),
        text(unavailable),
        ...groups.map(({ shapeGeometry: match }) =>
          text(deviationPt(match?.maxDeviationPt ?? null)),
        ),
      ],
    ]),
    ...archives.flatMap((archive, index) =>
      archiveIssues(labels[index]!, archive),
    ),
    ...groups.map((group) =>
      paragraph(
        `${groupName(group)} — ${group.note}${group.conversionFailure ? ` (Conversion failed: ${group.conversionFailure})` : ""}`,
      ),
    ),
  ];
  return renderMarkdown({ type: "root", children });
}
