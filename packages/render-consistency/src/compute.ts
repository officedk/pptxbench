import { compareFrame, type Size } from "@pptxbench/core";

import type { InputGroup } from "./input.ts";

type PageDifference = ReturnType<typeof compareFrame> & { page: number };
export type PairComparison = {
  left: string;
  right: string;
  pages: PageDifference[];
  distance: number | null;
  wholePageDistance: number | null;
  coverage: { compared: number; selected: number };
};

/** Each unordered pair is measured only on its own intersection of valid slides. */
export function compareGroups({
  groups,
  pages,
  size,
}: {
  groups: readonly Pick<InputGroup, "id" | "images">[];
  pages: readonly number[];
  size: Size;
}): PairComparison[] {
  const pairs: PairComparison[] = [];
  for (const [i, left] of groups.entries()) {
    for (const right of groups.slice(i + 1)) {
      const results: PageDifference[] = [];
      for (const page of pages) {
        const a = left.images.get(page);
        const b = right.images.get(page);
        if (a?.status === "ok" && b?.status === "ok")
          results.push({ page, ...compareFrame(a.rgb, b.rgb, size) });
      }
      pairs.push({
        left: left.id,
        right: right.id,
        pages: results,
        distance: results.length
          ? results.reduce((sum, x) => sum + x.distance, 0) / results.length
          : null,
        wholePageDistance: results.length
          ? results.reduce((sum, x) => sum + x.wholePageDistance, 0) /
            results.length
          : null,
        coverage: { compared: results.length, selected: pages.length },
      });
    }
  }
  return pairs;
}
