import type { WorkflowReport } from "./compute.ts";

type Workload = WorkflowReport["tracks"][string]["workloads"][string];
type Result = Workload["results"][number];

type Metric = {
  title: string;
  labels: readonly [string, string];
  colors: readonly [string, string];
  values: (result: Result) => readonly [number, number];
};

const latency: Metric = {
  title: "Latency (ms)",
  labels: ["P50", "P95"],
  colors: ["#24469e", "#6988dc"],
  values: ({ totalNs }) => [totalNs.p50 / 1e6, totalNs.p95 / 1e6],
};
const memory: Metric = {
  title: "Peak RSS (MiB)",
  labels: ["P50", "Maximum"],
  colors: ["#15665b", "#4aa798"],
  values: ({ peakRssBytes }) => [
    peakRssBytes.p50 / 2 ** 20,
    peakRssBytes.max / 2 ** 20,
  ],
};

const labelTop = 84;
const rowHeight = 49;
const barWidth = 342;

export function formatValue(value: number): string {
  return value > 0 && value < 0.01 ? value.toPrecision(2) : value.toFixed(2);
}

function escapeXml(value: string): string {
  return (
    value
      .toWellFormed()
      // XML 1.0 excludes these characters even when they enter via JSON escapes.
      .replace(
        /[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]/gu,
        "\ufffd",
      )
      .replaceAll("&", "&amp;")
      .replaceAll("<", "&lt;")
      .replaceAll(">", "&gt;")
  );
}

function metricPanel(workload: Workload, left: number, metric: Metric): string {
  const values = workload.results.map(metric.values);
  const max = values.reduce((maximum, [, high]) => Math.max(maximum, high), 0);
  const rows = values.map((row, index) =>
    row
      .map((value, series) => {
        const top = labelTop + index * rowHeight + series * 18;
        const width = (value / max) * barWidth;
        return `<rect x="${left}" y="${top}" width="${width}" height="13" fill="${metric.colors[series]}"><title>${metric.labels[series]} ${formatValue(value)}</title></rect>
      <text x="${left + width + 7}" y="${top + 11}" font-size="12">${formatValue(value)}</text>`;
      })
      .join("\n"),
  );
  const legend = metric.labels.map((label, index) => {
    const x = left + index * 78;
    return `<rect x="${x}" y="57" width="11" height="11" fill="${metric.colors[index]}"/>
      <text x="${x + 17}" y="67" font-size="12">${label}</text>`;
  });

  return `<g>
    <text x="${left}" y="43" font-weight="700">${metric.title}</text>
    ${legend.join("\n")}
    ${rows.join("\n")}
  </g>`;
}

export function chart(
  trackName: string,
  workload: Workload,
  groups: WorkflowReport["groups"],
): string {
  const width = 1170;
  const height = labelTop + workload.results.length * rowHeight + 12;
  const labels = workload.results.map(({ group, mode }, index) => {
    const name = groups[group]!.name;
    const characters = Array.from(name);
    const brief =
      characters.length > 26 ? characters.slice(0, 25).join("") + "…" : name;
    const y = labelTop + index * rowHeight;
    return `<text x="18" y="${y + 13}" font-weight="600"><title>${escapeXml(name)} (${mode})</title>${escapeXml(brief)}</text>
    <text x="18" y="${y + 29}" fill="#475569" font-size="12">${mode}</text>`;
  });
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${width}" height="${height}" viewBox="0 0 ${width} ${height}" role="img" aria-labelledby="title">
  <title id="title">${escapeXml(trackName)} · ${escapeXml(workload.name)} · latency and peak RSS</title>
  <rect width="100%" height="100%" rx="8" fill="#f8fafc"/>
  <defs><clipPath id="labels"><rect x="0" y="0" width="226" height="${height}"/></clipPath></defs>
  <g fill="#0f172a" font-family="system-ui, sans-serif" font-size="14">
    <g clip-path="url(#labels)">
      ${labels.join("\n")}
    </g>
    ${metricPanel(workload, 240, latency)}
    ${metricPanel(workload, 705, memory)}
  </g>
</svg>
`;
}
