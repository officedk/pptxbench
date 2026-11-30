import type { InputGroup } from "./input.ts";

/** Compare equal-sized, white-backed sRGB rasters. Each byte of the returned
 * plane is also the heatmap intensity, before any presentation color mapping. */
export function comparePixels(left: Uint8Array, right: Uint8Array) {
  if (!left.length || left.length !== right.length || left.length % 3 !== 0) {
    throw new Error("Expected two equally sized RGB rasters");
  }
  const differences = Buffer.allocUnsafe(left.length / 3);
  let sum = 0;
  for (let pixel = 0; pixel < differences.length; pixel++) {
    const offset = pixel * 3;
    const delta = Math.max(
      Math.abs(left[offset]! - right[offset]!),
      Math.abs(left[offset + 1]! - right[offset + 1]!),
      Math.abs(left[offset + 2]! - right[offset + 2]!),
    );
    differences[pixel] = delta;
    sum += delta;
  }
  return { differences, distance: sum / (255 * differences.length) };
}

type PageDifference = ReturnType<typeof comparePixels> & { page: number };
export type PairComparison = {
  left: string;
  right: string;
  pages: PageDifference[];
  distance: number | null;
  coverage: { compared: number; selected: number };
};

/** Each unordered pair is measured only on its own intersection of valid slides. */
export function compareGroups({
  groups,
  pages,
}: {
  groups: readonly Pick<InputGroup, "id" | "images">[];
  pages: readonly number[];
}): PairComparison[] {
  const pairs: PairComparison[] = [];
  for (const [i, left] of groups.entries()) {
    for (const right of groups.slice(i + 1)) {
      const results: PageDifference[] = [];
      for (const page of pages) {
        const a = left.images.get(page);
        const b = right.images.get(page);
        if (a?.status === "ok" && b?.status === "ok")
          results.push({ page, ...comparePixels(a.rgb, b.rgb) });
      }
      pairs.push({
        left: left.id,
        right: right.id,
        pages: results,
        distance: results.length
          ? results.reduce((sum, x) => sum + x.distance, 0) / results.length
          : null,
        coverage: { compared: results.length, selected: pages.length },
      });
    }
  }
  return pairs;
}
