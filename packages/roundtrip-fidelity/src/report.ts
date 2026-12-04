import {
  type Capture,
  type OoxmlProbe,
  type Size,
  type matchParagraphs,
  type tileGrid,
} from "@pptxbench/core";

export type Participant = { name: string; version: string; note: string };
export type Archive = Omit<OoxmlProbe, "paragraphs">;
export type Render = { page: number } & (
  | Exclude<Capture, { status: "ok" }>
  | { status: "ok"; asset: string }
);
export type PageDistance = {
  page: number;
  distance: number;
  wholePageDistance: number;
  selectedTiles: number[];
  figure: string;
};
export type Group = Participant & {
  id: string;
  conversionFailure?: string | undefined;
  archive: Archive | null;
  paragraphMatch: ReturnType<typeof matchParagraphs> | null;
  renders: Render[];
  comparison: ReturnType<typeof averagePages> & { pages: PageDistance[] };
};

export type SampleReport = {
  benchmarkVersion: string;
  sample: string;
  inputSha256: string;
  size: Size;
  pages: number[];
  metric: ReturnType<typeof tileGrid> & { id: "top-tile-mean-max-rgb" };
  referenceEngine: Participant & { renders: Render[] };
  source: Archive;
  groups: Group[];
};

export function averagePages(
  pages: readonly Pick<PageDistance, "distance" | "wholePageDistance">[],
  selected: number,
) {
  const compared = pages.length;
  return {
    distance: compared
      ? pages.reduce((sum, page) => sum + page.distance, 0) / compared
      : null,
    wholePageDistance: compared
      ? pages.reduce((sum, page) => sum + page.wholePageDistance, 0) / compared
      : null,
    coverage: { compared, selected },
  };
}
