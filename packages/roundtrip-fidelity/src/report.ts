import {
  type Capture,
  type Hotspot,
  type OoxmlProbe,
  type Size,
  type matchFontSelections,
  type matchParagraphs,
  type matchShapeGeometry,
  type pageMetric,
} from "@pptxbench/core";

export type Participant = { name: string; version: string; note: string };
export type Archive = Pick<OoxmlProbe, "integrity" | "structure">;
export type Render = { page: number } & (
  | Exclude<Capture, { status: "ok" }>
  | { status: "ok"; asset: string }
);
export type PageDistance = {
  page: number;
  distance: number;
  hotspots: Hotspot[];
  figure: string;
};
export type Group = Participant & {
  id: string;
  conversionFailure?: string | undefined;
  archive: Archive | null;
  paragraphMatch: ReturnType<typeof matchParagraphs> | null;
  fontMatch: ReturnType<typeof matchFontSelections> | null;
  shapeGeometry: ReturnType<typeof matchShapeGeometry> | null;
  renders: Render[];
  comparison: ReturnType<typeof averagePages> & { pages: PageDistance[] };
};

export type SampleReport = {
  benchmarkVersion: string;
  sample: string;
  inputSha256: string;
  size: Size;
  pages: number[];
  metric: ReturnType<typeof pageMetric>;
  referenceEngine: Participant & { renders: Render[] };
  source: Archive;
  groups: Group[];
};

export function averagePages(
  pages: readonly Pick<PageDistance, "distance">[],
  selected: number,
) {
  const compared = pages.length;
  return {
    distance: compared
      ? pages.reduce((sum, page) => sum + page.distance, 0) / compared
      : null,
    coverage: { compared, selected },
  };
}
