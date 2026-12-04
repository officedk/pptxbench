import { mkdir, writeFile } from "node:fs/promises";
import path from "node:path";

import { link, renderMarkdown, table, text } from "@pptxbench/core";
import type { Heading, Paragraph, Root } from "mdast";

import { chart, formatValue } from "./chart.ts";
import type { WorkflowReport } from "./compute.ts";

function heading(depth: Heading["depth"], label: string): Heading {
  return { type: "heading", depth, children: [text(label)] };
}

function paragraph(value: string): Paragraph {
  return { type: "paragraph", children: [text(value)] };
}

function reportTable(rows: string[][]) {
  return table(rows.map((row) => row.map(text)));
}

function milliseconds(value: number): string {
  return formatValue(value / 1e6);
}

function mebibytes(value: number): string {
  return formatValue(value / 2 ** 20);
}

function reportSummary(report: WorkflowReport): Root {
  const env = report.environment;
  return {
    type: "root",
    children: [
      heading(1, report.case),
      {
        type: "paragraph",
        children: [link("Structured report", "report.json")],
      },
      paragraph(`Input SHA-256 ${report.inputSha256}`),
      paragraph(
        `Baseline ${report.groups[report.baseline.group]!.name} (${report.baseline.mode})`,
      ),
      paragraph(
        "P50 and P95 use linear interpolation across formal runs. MAD is the median absolute deviation from P50. Throughput uses rendered pages per median end-to-end second. Speedup divides the baseline P50 by the group P50. Stage shares are medians of each run’s stage-to-total ratio.",
      ),
      heading(2, "Collection environment"),
      reportTable([
        ["Property", "Value"],
        ["CPU", env.cpu],
        ["Logical cores", String(env.logicalCores)],
        ["Memory (bytes)", String(env.memoryBytes)],
        ["Operating system", env.os],
        ["Kernel", env.kernel],
        ["Container image", env.containerImageDigest],
      ]),
      reportTable([["Tool", "Version"], ...Object.entries(env.toolVersions)]),
      reportTable([
        ["Group", "Name", "Version"],
        ...Object.entries(report.groups).map(([id, group]) => [
          id,
          group.name,
          group.version,
        ]),
      ]),
    ],
  };
}

type Workload = WorkflowReport["tracks"][string]["workloads"][string];

function workloadSummary(
  workload: Workload,
  groups: WorkflowReport["groups"],
  chartPath: string,
): Root["children"] {
  const { slideCount, renderedPages, size, dpi, results } = workload;
  const label = (group: string) => groups[group]!.name;
  return [
    heading(3, workload.name),
    paragraph(
      `${slideCount} total slides · rendered pages ${renderedPages.join(", ")} · ${size.width} × ${size.height} px at ${dpi} DPI`,
    ),
    {
      type: "paragraph",
      children: [
        {
          type: "image",
          url: chartPath,
          alt: `Latency, peak RSS, and stage timings for ${workload.name}`,
        },
      ],
    },
    heading(4, "End-to-end latency, throughput, and memory"),
    reportTable([
      [
        "Group",
        "Mode",
        "Warmups",
        "Runs",
        "P50 (ms)",
        "P95 (ms)",
        "MAD (ms)",
        "Rendered pages/s",
        "Speedup",
        "Peak RSS P50 (MiB)",
        "Peak RSS max (MiB)",
      ],
      ...results.map((result) => [
        label(result.group),
        result.mode,
        String(result.warmupRuns),
        String(result.sampleRuns),
        milliseconds(result.totalNs.p50),
        milliseconds(result.totalNs.p95),
        milliseconds(result.totalNs.mad),
        formatValue(result.pagesPerSecond),
        formatValue(result.speedup) + "×",
        mebibytes(result.peakRssBytes.p50),
        mebibytes(result.peakRssBytes.max),
      ]),
    ]),
    heading(4, "Stage latency and share of end-to-end time"),
    reportTable([
      ["Group", "Mode", "Stage", "P50 (ms)", "P95 (ms)", "MAD (ms)", "Share"],
      ...results.flatMap((result) =>
        Object.entries(result.phases).map(([phase, durations]) => [
          label(result.group),
          result.mode,
          phase,
          milliseconds(durations.p50),
          milliseconds(durations.p95),
          milliseconds(durations.mad),
          (durations.share * 100).toFixed(1) + "%",
        ]),
      ),
    ]),
  ];
}

export async function writeOutput(
  directory: string,
  report: WorkflowReport,
): Promise<void> {
  const charts = path.join(directory, "charts");
  await mkdir(charts);
  const readme = reportSummary(report);
  for (const [trackIndex, track] of Object.values(report.tracks).entries()) {
    readme.children.push(heading(2, track.name));
    for (const [index, workload] of Object.values(track.workloads).entries()) {
      const file = `track-${trackIndex + 1}-workload-${index + 1}.svg`;
      await writeFile(
        path.join(charts, file),
        chart(track.name, workload, report.groups),
      );
      readme.children.push(
        ...workloadSummary(workload, report.groups, "charts/" + file),
      );
    }
  }
  await writeFile(path.join(directory, "README.md"), renderMarkdown(readme));
  await writeFile(
    path.join(directory, "report.json"),
    JSON.stringify(report, null, 2) + "\n",
  );
}
