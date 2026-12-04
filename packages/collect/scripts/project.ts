import { readFileSync } from "node:fs";
import { join, sep } from "node:path";
import { pathToFileURL } from "node:url";

import type { WorkflowRun } from "../src/workflow.ts";

export const canvas = { width: 1280, height: 720 };
export const unitsPerInch = 96;
export const fontFamily = "Jost";
export const fontDirectory = pathToFileURL(join(process.cwd(), "fonts") + sep);
export const image = new URL("../assets/relay-network.png", import.meta.url);
export const imageAlt = "Five relay stations connected by a network path";
export const theme = {
  name: "Relay operations",
  colors: {
    dk1: "123243",
    lt1: "F6FAFC",
    dk2: "204B5D",
    lt2: "EAF3F5",
    accent1: "2A8888",
    accent2: "AF5413",
    accent3: "3D6293",
    accent4: "933D5B",
    accent5: "006B55",
    accent6: "717459",
    hlink: "145FA0",
    folHlink: "824AAD",
  },
};

export const labels = ["North", "East", "South", "West"];
export const seriesNames = ["Observed", "Target"];

export type ProjectPage = {
  number: number;
  title: string;
  lead: string;
  detail: string;
  observed: number[];
  targets: number[];
  withImage: boolean;
  offset: number;
};

type Project = {
  pages: ProjectPage[];
  revisePage?: number;
};

const reviewTopics = [
  "Network overview",
  "Northern relay",
  "Eastern relay",
  "Southern relay",
  "Service capacity",
  "Path redundancy",
  "Traffic distribution",
  "Recovery targets",
  "Maintenance windows",
  "Operating priorities",
];

export function createProject(run: WorkflowRun): Project {
  const pages = Array.from({ length: run.slideCount }, (_, index) => {
    const number = index + 1;
    const topic =
      run.workload === "comprehensive"
        ? reviewTopics[index]
        : run.workload === "brief"
          ? "Operations brief"
          : "Daily station readings";
    const observed = labels.map(
      (_, position) => 38 + ((number * 7 + position * 11) % 48),
    );
    const targets = labels.map((_, position) => 64 + position * 5);
    return {
      number,
      title: `Relay ${String(number).padStart(2, "0")} - ${topic}`,
      lead: "Operations update. ",
      detail: `Observed availability is ${observed[0]} percent in the northern sector.`,
      observed,
      targets,
      withImage:
        run.workload === "comprehensive" && (number === 1 || number === 6),
      offset: 0,
    };
  });
  return run.track === "revise-single-slide"
    ? { pages, revisePage: run.pages[0]! }
    : { pages };
}

export function openProject(file: string): ProjectPage[] {
  const { pages, revisePage } = JSON.parse(
    readFileSync(file, "utf8"),
  ) as Project;
  return pages.map((page) => {
    if (page.number !== revisePage) return page;
    const [first, ...remaining] = page.observed;
    const corrected = first! + 7;
    return {
      ...page,
      title: page.title + " (revised)",
      lead: "Revised operations update. ",
      detail: `Observed availability is ${corrected} percent after calibration.`,
      observed: [corrected, ...remaining],
      offset: 36,
    };
  });
}

export function tableRows(page: ProjectPage): string[][] {
  return [
    ["Sector", ...seriesNames],
    ...labels.map((label, index) => [
      label,
      String(page.observed[index]),
      String(page.targets[index]),
    ]),
  ];
}

export function positions(page: ProjectPage) {
  return {
    title: [68, 55, 1120, 68] as const,
    overview: [68, 142, 1060, 46] as const,
    figure: [68, 200 + page.offset, 530, 360] as const,
    table: [652, 226 + page.offset, 515, 222] as const,
    image: [892, 471 + page.offset, 280, 119] as const,
  };
}
