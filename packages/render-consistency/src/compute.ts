import {
  createFrameComparator,
  type FrameComparison,
  type Size,
} from "@pptxbench/core";

import type { InputGroup } from "./input.ts";

type Group = Pick<InputGroup, "id" | "images">;
type PageDifference = FrameComparison & { page: number };
export type PairComparison = {
  left: string;
  right: string;
  pages: PageDifference[];
  distance: number | null;
  coverage: { compared: number; selected: number };
};

export function groupPairs(groups: readonly Group[]) {
  return groups.flatMap((_, i) =>
    groups.slice(i + 1).map((_, j) => [i, i + j + 1] as const),
  );
}

export function compareSlide(
  groups: readonly Group[],
  pairs: ReturnType<typeof groupPairs>,
  page: number,
  size: Size,
) {
  const compare = createFrameComparator(size);
  return pairs.flatMap(([a, b], pair) => {
    const left = groups[a]!.images.get(page);
    const right = groups[b]!.images.get(page);
    if (left?.status !== "ok" || right?.status !== "ok") return [];
    return [
      {
        pair,
        left: left.rgb,
        right: right.rgb,
        result: { page, ...compare(left.rgb, right.rgb) },
      },
    ];
  });
}

export function summarizePages(
  pages: readonly { distance: number }[],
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

/** Each unordered pair is measured only on its own intersection of valid slides. */
export function compareGroups({
  groups,
  pages,
  size,
}: {
  groups: readonly Group[];
  pages: readonly number[];
  size: Size;
}): PairComparison[] {
  const pairs = groupPairs(groups);
  const results: PageDifference[][] = pairs.map(() => []);
  for (const page of pages) {
    for (const { pair, result } of compareSlide(groups, pairs, page, size)) {
      results[pair]!.push(result);
    }
  }
  return pairs.map(([a, b], i) => ({
    left: groups[a]!.id,
    right: groups[b]!.id,
    pages: results[i]!,
    ...summarizePages(results[i]!, pages.length),
  }));
}
