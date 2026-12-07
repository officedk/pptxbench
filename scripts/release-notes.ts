import { readFile } from "node:fs/promises";
import path from "node:path";

import type { WorkflowReport } from "@pptxbench/workflow-perf";

import {
  checksumsFileName,
  inputsArchiveName,
  reportsArchiveName,
  sdkTarballName,
} from "./release-bundle.ts";
import { sampleDirectories, type SuiteInput } from "./snapshot.ts";

type RenderReport = {
  readonly pairs: readonly {
    readonly left: string;
    readonly right: string;
    readonly distance: number | null;
    readonly coverage: { readonly compared: number; readonly selected: number };
  }[];
};

type RoundtripReport = {
  readonly groups: readonly {
    readonly id: string;
    readonly comparison: {
      readonly distance: number | null;
      readonly coverage: {
        readonly compared: number;
        readonly selected: number;
      };
    };
    readonly archives: {
      readonly passed: number;
      readonly selected: number;
      readonly rate: number;
    };
    readonly paragraphMatch: {
      readonly matched: number;
      readonly original: number;
      readonly rate: number | null;
    };
    readonly fontMatch: {
      readonly matched: number;
      readonly original: number;
      readonly rate: number | null;
    };
    readonly shapeGeometry: {
      readonly withinTolerance: number;
      readonly original: number;
      readonly rate: number | null;
      readonly maxDeviationPt: number | null;
    };
  }[];
};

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

function escapeCell(value: string): string {
  return value
    .replaceAll("\\", "\\\\")
    .replaceAll("|", "\\|")
    .replaceAll("\n", " ");
}

function markdownTable(
  headers: readonly string[],
  rows: readonly (readonly string[])[],
): string {
  const headerLine = `| ${headers.map(escapeCell).join(" | ")} |`;
  const dividerLine = `| ${headers.map(() => "---").join(" | ")} |`;
  const bodyLines = rows.map((row) => `| ${row.map(escapeCell).join(" | ")} |`);
  return [headerLine, dividerLine, ...bodyLines].join("\n");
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

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === "object" && value !== null && !Array.isArray(value);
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
    const manifests = input.samples
      ? (await sampleDirectories(input.directory)).map((sample) =>
          path.join(input.directory, sample, "case.json"),
        )
      : [path.join(input.directory, "case.json")];
    for (const manifestPath of manifests) {
      const parsed = JSON.parse(
        await readFile(manifestPath, "utf8"),
      ) as unknown;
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

function expectObject(value: unknown, label: string): Record<string, unknown> {
  if (!isRecord(value)) throw new Error(`Expected object for ${label}.`);
  return value;
}

function parseRenderReport(value: unknown): RenderReport {
  const root = expectObject(value, "render-consistency report");
  if (!Array.isArray(root.pairs))
    throw new Error("Expected pairs array in render-consistency report.");
  return root as RenderReport;
}

function parseRoundtripReport(value: unknown): RoundtripReport {
  const root = expectObject(value, "roundtrip-fidelity report");
  if (!Array.isArray(root.groups))
    throw new Error("Expected groups array in roundtrip-fidelity report.");
  return root as RoundtripReport;
}

function parseWorkflowReport(value: unknown): WorkflowReport {
  const root = expectObject(value, "workflow-perf report");
  if (!isRecord(root.environment) || !isRecord(root.tracks))
    throw new Error("Expected environment and tracks in workflow-perf report.");
  return root as WorkflowReport;
}

/** Render minimal, deterministic pure-table release notes with no prose or relative links. */
export async function renderReleaseNotes(
  options: ReleaseNotesInput,
): Promise<string> {
  const [renderReport, roundtripReport, workflowReport, groupVersions] =
    await Promise.all([
      readJsonFile(
        path.join(options.reportsRoot, "render-consistency", "report.json"),
      ).then(parseRenderReport),
      readJsonFile(
        path.join(options.reportsRoot, "roundtrip-fidelity", "report.json"),
      ).then(parseRoundtripReport),
      readJsonFile(
        path.join(options.reportsRoot, "workflow-perf", "report.json"),
      ).then(parseWorkflowReport),
      collectGroupVersions(options.inputs),
    ]);

  const provenanceRows: [string, string][] = [
    ["Snapshot tag", `\`${options.tag}\``],
    ["Package", `\`${options.sdk.name}\``],
    ["Version", `\`${options.sdk.version}\``],
  ];
  if (options.sdk.commit !== undefined) {
    provenanceRows.push(["Source commit", `\`${options.sdk.commit}\``]);
  }
  provenanceRows.push(["SDK tarball SHA-256", `\`${options.sdk.sha256}\``]);

  const artifactRows = options.artifacts.map(({ fileName, bytes, sha256 }) => [
    `\`${fileName}\``,
    String(bytes),
    `\`${sha256}\``,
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

  return (
    [
      `# ${options.tag}`,
      "",
      "## Artifacts",
      "",
      markdownTable(["Property", "Value"], provenanceRows),
      "",
      markdownTable(["File", "Size (bytes)", "SHA-256"], artifactRows),
      "",
      "## Environment and versions",
      "",
      markdownTable(
        ["Suite", "Group", "Name", "Version"],
        groupVersions.map((entry) => [
          entry.suite,
          entry.group,
          entry.name,
          entry.version,
        ]),
      ),
      "",
      markdownTable(["Host property", "Value"], hostRows),
      "",
      markdownTable(["Workflow tool", "Version"], toolRows),
      "",
      "## Render consistency",
      "",
      markdownTable(
        ["Pair", "Page distance (sppd-v1)", "Coverage"],
        renderRows,
      ),
      "",
      "## Round-trip fidelity",
      "",
      markdownTable(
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
      "",
      "## Workflow performance",
      "",
      markdownTable(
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
      "",
      "## Offline verification",
      "",
      "```sh",
      `gh release download ${options.tag} --repo officedk/pptxbench`,
      `sha256sum -c ${checksumsFileName}`,
      `tar -xzf ${inputsArchiveName}`,
      `tar -xzf ${reportsArchiveName}`,
      "pnpm install --frozen-lockfile",
      `pnpm replay ./ --pptxdk ./${sdkTarballName} --check`,
      "```",
    ].join("\n") + "\n"
  );
}
