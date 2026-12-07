import { readFile } from "node:fs/promises";
import path from "node:path";

import { renderMarkdown, table, text } from "@pptxbench/core";
import { z } from "zod";

import {
  checksumsFileName,
  inputsArchiveName,
  reportsArchiveName,
  sdkTarballName,
} from "./release-bundle.ts";
import { isRecord, suiteManifestPaths, type SuiteInput } from "./snapshot.ts";

const coverageSchema = z.object({
  compared: z.number(),
  selected: z.number(),
});

const renderReportSchema = z.object({
  pairs: z.array(
    z.object({
      left: z.string(),
      right: z.string(),
      distance: z.number().nullable(),
      coverage: coverageSchema,
    }),
  ),
});

const matchSchema = z.object({
  matched: z.number(),
  original: z.number(),
  rate: z.number().nullable(),
});

const roundtripReportSchema = z.object({
  groups: z.array(
    z.object({
      id: z.string(),
      comparison: z.object({
        distance: z.number().nullable(),
        coverage: coverageSchema,
      }),
      archives: z.object({
        passed: z.number(),
        selected: z.number(),
        rate: z.number(),
      }),
      paragraphMatch: matchSchema,
      fontMatch: matchSchema,
      shapeGeometry: z.object({
        withinTolerance: z.number(),
        original: z.number(),
        rate: z.number().nullable(),
        maxDeviationPt: z.number().nullable(),
      }),
    }),
  ),
});

const workflowReportSchema = z.object({
  environment: z.object({
    cpu: z.string(),
    logicalCores: z.number(),
    memoryBytes: z.number(),
    os: z.string(),
    kernel: z.string(),
    toolVersions: z.record(z.string(), z.string()),
  }),
  groups: z.record(
    z.string(),
    z.object({
      name: z.string(),
      version: z.string(),
    }),
  ),
  tracks: z.record(
    z.string(),
    z.object({
      name: z.string(),
      workloads: z.record(
        z.string(),
        z.object({
          name: z.string(),
          results: z.array(
            z.object({
              group: z.string(),
              mode: z.string(),
              totalNs: z.object({ p50: z.number() }),
              speedup: z.number(),
              peakRssBytes: z.object({ p50: z.number() }),
            }),
          ),
        }),
      ),
    }),
  ),
});

type GroupEntry = {
  readonly suite: string;
  readonly group: string;
  readonly name: string;
  readonly version: string;
};

export type ReleaseNotesInput = {
  readonly tag: string;
  readonly sdk: {
    readonly name: string;
    readonly version: string;
    readonly sha256: string;
    readonly commit?: string | undefined;
  };
  readonly artifacts: readonly {
    readonly fileName: string;
    readonly bytes: number;
    readonly sha256: string;
  }[];
  readonly inputs: readonly SuiteInput[];
  readonly reportsRoot: string;
};

function sanitizeInline(value: string): string {
  return value.replaceAll(/\r\n|\r|\n/gu, " ");
}

function cellText(value: string) {
  return text(sanitizeInline(value));
}

function inlineCode(value: string) {
  return { type: "inlineCode" as const, value: sanitizeInline(value) };
}

function heading(depth: 1 | 2, label: string) {
  return { type: "heading" as const, depth, children: [cellText(label)] };
}

function textTable(
  headers: readonly string[],
  rows: readonly (readonly string[])[],
) {
  return table([
    headers.map(cellText),
    ...rows.map((row) => row.map(cellText)),
  ]);
}

function formatFixed(value: number | null, digits: number): string {
  return value === null ? "—" : value.toFixed(digits);
}

function formatRatio(
  matched: number,
  total: number,
  rate: number | null,
): string {
  return rate === null
    ? "—"
    : `${matched}/${total} (${(rate * 100).toFixed(1)}%)`;
}

function formatMs(ns: number): string {
  return (ns / 1e6).toFixed(2);
}

function formatMiB(bytes: number): string {
  return (bytes / 2 ** 20).toFixed(2);
}

async function collectGroupVersions(
  inputs: readonly SuiteInput[],
): Promise<GroupEntry[]> {
  const seen = new Map<string, GroupEntry>();
  const add = (suite: string, group: string, entry: unknown) => {
    if (!isRecord(entry)) return;
    const name = typeof entry.name === "string" ? entry.name : group;
    const version = typeof entry.version === "string" ? entry.version : "—";
    const key = `${suite}\0${group}\0${name}\0${version}`;
    if (!seen.has(key)) {
      seen.set(key, { suite, group, name, version });
    }
  };

  for (const input of inputs) {
    for (const { filePath } of await suiteManifestPaths(input)) {
      const parsed = JSON.parse(await readFile(filePath, "utf8")) as unknown;
      if (!isRecord(parsed)) continue;
      if (isRecord(parsed.referenceEngine)) {
        add(input.suite, "reference", parsed.referenceEngine);
      }
      if (isRecord(parsed.groups)) {
        for (const [group, meta] of Object.entries(parsed.groups)) {
          add(input.suite, group, meta);
        }
      }
    }
  }

  return [...seen.values()].toSorted((left, right) => {
    const a = `${left.suite}\0${left.group}\0${left.version}`;
    const b = `${right.suite}\0${right.group}\0${right.version}`;
    return a < b ? -1 : a > b ? 1 : 0;
  });
}

async function readJsonFile(filePath: string): Promise<unknown> {
  return JSON.parse(await readFile(filePath, "utf8")) as unknown;
}

/** Render minimal, deterministic pure-table release notes via @pptxbench/core's mdast serializer. */
export async function renderReleaseNotes(
  options: ReleaseNotesInput,
): Promise<string> {
  const [renderReport, roundtripReport, workflowReport, groupVersions] =
    await Promise.all([
      readJsonFile(
        path.join(options.reportsRoot, "render-consistency", "report.json"),
      ).then((value) => renderReportSchema.parse(value)),
      readJsonFile(
        path.join(options.reportsRoot, "roundtrip-fidelity", "report.json"),
      ).then((value) => roundtripReportSchema.parse(value)),
      readJsonFile(
        path.join(options.reportsRoot, "workflow-perf", "report.json"),
      ).then((value) => workflowReportSchema.parse(value)),
      collectGroupVersions(options.inputs),
    ]);

  const provenanceRows = [
    [cellText("Snapshot tag"), inlineCode(options.tag)],
    [cellText("Package"), inlineCode(options.sdk.name)],
    [cellText("Version"), inlineCode(options.sdk.version)],
    ...(options.sdk.commit === undefined
      ? []
      : [[cellText("Source commit"), inlineCode(options.sdk.commit)]]),
    [cellText("SDK tarball SHA-256"), inlineCode(options.sdk.sha256)],
  ];

  const artifactRows = options.artifacts.map(({ fileName, bytes, sha256 }) => [
    inlineCode(fileName),
    cellText(String(bytes)),
    inlineCode(sha256),
  ]);

  const env = workflowReport.environment;
  const hostRows: [string, string][] = [
    ["CPU", env.cpu],
    ["Logical cores", String(env.logicalCores)],
    ["Memory (bytes)", String(env.memoryBytes)],
    ["Operating system", env.os],
    ["Kernel", env.kernel],
  ];
  const toolRows = Object.entries(env.toolVersions)
    .toSorted(([left], [right]) => (left < right ? -1 : left > right ? 1 : 0))
    .map(([tool, version]) => [tool, version]);

  const renderRows = renderReport.pairs.map((pair) => [
    `${pair.left} × ${pair.right}`,
    formatFixed(pair.distance, 3),
    `${pair.coverage.compared}/${pair.coverage.selected}`,
  ]);

  const roundtripRows = roundtripReport.groups.map((group) => [
    group.id,
    formatFixed(group.comparison.distance, 4),
    `${group.comparison.coverage.compared}/${group.comparison.coverage.selected}`,
    formatRatio(
      group.archives.passed,
      group.archives.selected,
      group.archives.rate,
    ),
    formatRatio(
      group.paragraphMatch.matched,
      group.paragraphMatch.original,
      group.paragraphMatch.rate,
    ),
    formatRatio(
      group.fontMatch.matched,
      group.fontMatch.original,
      group.fontMatch.rate,
    ),
    formatRatio(
      group.shapeGeometry.withinTolerance,
      group.shapeGeometry.original,
      group.shapeGeometry.rate,
    ),
    group.shapeGeometry.maxDeviationPt === null
      ? "—"
      : `${group.shapeGeometry.maxDeviationPt.toFixed(4)} pt`,
  ]);

  const workflowRows: string[][] = [];
  for (const track of Object.values(workflowReport.tracks)) {
    for (const workload of Object.values(track.workloads)) {
      for (const result of workload.results) {
        const groupLabel =
          workflowReport.groups[result.group]?.name ?? result.group;
        workflowRows.push([
          track.name,
          workload.name,
          groupLabel,
          result.mode,
          formatMs(result.totalNs.p50),
          `${result.speedup.toFixed(2)}×`,
          formatMiB(result.peakRssBytes.p50),
        ]);
      }
    }
  }

  return renderMarkdown({
    type: "root",
    children: [
      heading(1, options.tag),
      heading(2, "Artifacts"),
      table([[cellText("Property"), cellText("Value")], ...provenanceRows]),
      table([
        [cellText("File"), cellText("Size (bytes)"), cellText("SHA-256")],
        ...artifactRows,
      ]),
      heading(2, "Environment and versions"),
      textTable(
        ["Suite", "Group", "Name", "Version"],
        groupVersions.map((entry) => [
          entry.suite,
          entry.group,
          entry.name,
          entry.version,
        ]),
      ),
      textTable(["Host property", "Value"], hostRows),
      textTable(["Workflow tool", "Version"], toolRows),
      heading(2, "Render consistency"),
      textTable(["Pair", "Page distance (sppd-v1)", "Coverage"], renderRows),
      heading(2, "Round-trip fidelity"),
      textTable(
        [
          "Group",
          "Page distance (sppd-v1)",
          "Coverage",
          "Complete archives",
          "Exact paragraphs",
          "Font family match",
          "Shape boxes <= 1 pt",
          "Max box deviation",
        ],
        roundtripRows,
      ),
      heading(2, "Workflow performance"),
      textTable(
        [
          "Track",
          "Workload",
          "Group",
          "Mode",
          "P50 (ms)",
          "Speedup",
          "Peak RSS P50 (MiB)",
        ],
        workflowRows,
      ),
      heading(2, "Offline verification"),
      {
        type: "code",
        lang: "sh",
        value: [
          `gh release download ${options.tag} --repo officedk/pptxbench`,
          `sha256sum -c ${checksumsFileName}`,
          `tar -xzf ${inputsArchiveName}`,
          `tar -xzf ${reportsArchiveName}`,
          "pnpm install --frozen-lockfile",
          `pnpm replay ./ --pptxdk ./${sdkTarballName} --check`,
        ].join("\n"),
      },
    ],
  });
}
