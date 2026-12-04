import type { WorkflowReport } from "./compute.ts";
import { phases } from "./input.ts";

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
const phaseLabels = {
  generate: "Generate",
  validate: "Validate",
  render: "Render",
  inspect: "Inspect",
} as const;

export function formatValue(value: number): string {
  return value > 0 && value < 0.01 ? value.toPrecision(2) : value.toFixed(2);
}

function escapeXml(value: string): string {
  return value
    .toWellFormed()
    .replace(
      // oxlint-disable-next-line no-control-regex -- XML 1.0 forbids these code points.
      /[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]/gu,
      "\ufffd",
    )
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;");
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

function stagePanels(workload: Workload): string {
  const max = Math.max(
    ...workload.results.flatMap((result) =>
      phases.map((phase) => result.phases[phase].p50),
    ),
  );
  return phases
    .map((phase, index) => {
      const left = 240 + index * 230;
      const rows = workload.results.map((result, row) => {
        const { p50, share } = result.phases[phase];
        const top = labelTop + row * rowHeight;
        const width = (p50 / max) * 204;
        const label = `${formatValue(p50 / 1e6)} ms (${(share * 100).toFixed(1)}%)`;
        return `<rect x="${left}" y="${top}" width="${width}" height="13" fill="#24469e"/>
      <text x="${left}" y="${top + 29}" font-size="12">${label}</text>`;
      });
      return `<text x="${left}" y="67" font-weight="600">${phaseLabels[phase]}</text>
    ${rows.join("\n")}`;
    })
    .join("\n");
}

export function chart(
  trackName: string,
  workload: Workload,
  groups: WorkflowReport["groups"],
): string {
  const width = 1170;
  const panelHeight = labelTop + workload.results.length * rowHeight + 12;
  const height = panelHeight * 2;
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
  <title id="title">${escapeXml(trackName)} · ${escapeXml(workload.name)} · latency, peak RSS, and stage timings</title>
  <rect width="100%" height="100%" rx="8" fill="#f8fafc"/>
  <defs><clipPath id="label-clip"><rect x="0" y="0" width="226" height="${panelHeight}"/></clipPath></defs>
  <g fill="#0f172a" font-family="system-ui, sans-serif" font-size="14">
    <g id="labels" clip-path="url(#label-clip)">
      ${labels.join("\n")}
    </g>
    ${metricPanel(workload, 240, latency)}
    ${metricPanel(workload, 705, memory)}
    <g transform="translate(0 ${panelHeight})">
      <path d="M18 0H1152" stroke="#cbd5e1"/>
      <text x="240" y="43" font-weight="700">Stage P50 latency and median end-to-end share</text>
      <use href="#labels"/>
      ${stagePanels(workload)}
    </g>
  </g>
</svg>
`;
}
