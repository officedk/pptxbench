import assert from "node:assert/strict";
import { test } from "node:test";

import { comparePage, comparePixels } from "@pptxbench/render-consistency";

void test("one changed pixel out of four contributes one quarter of a page", () => {
  const left = Buffer.alloc(12);
  const right = Buffer.from([255, 255, 255, 0, 0, 0, 0, 0, 0, 0, 0, 0]);
  const { differences, distance } = comparePixels(left, right);
  assert.equal(distance, 0.25);
  assert.deepEqual([...differences], [255, 0, 0, 0]);
  assert.equal(comparePixels(left, left).distance, 0);
});

void test("pairs by original slide number and leaves empty intersections unscored", async () => {
  const { compareGroups } = await import("@pptxbench/render-consistency");
  const image = {
    status: "ok" as const,
    rgb: Buffer.from([0, 0, 0]),
    png: Buffer.alloc(0),
  };
  const absent = { status: "missing" as const };
  const groups = ["a", "b", "c"].map((id) => ({
    id,
    name: id,
    version: "1",
    images: new Map<number, typeof image | typeof absent>([
      [1, id === "c" ? absent : image],
      [3, id === "a" ? image : absent],
    ]),
  }));
  const pairs = compareGroups({
    groups,
    pages: [1, 3],
    size: { width: 1, height: 1 },
  });
  assert.deepEqual(
    pairs.map(({ left, right, distance, coverage }) => [
      left,
      right,
      distance,
      coverage,
    ]),
    [
      ["a", "b", 0, { compared: 1, selected: 2 }],
      ["a", "c", null, { compared: 0, selected: 2 }],
      ["b", "c", null, { compared: 0, selected: 2 }],
    ],
  );
  assert.deepEqual(
    pairs[0]?.pages.map((p) => p.page),
    [1],
  );
});

void test("moving a colored shape marks the vacated and occupied pixels", () => {
  const dark = Buffer.alloc(18);
  const moved = Buffer.alloc(18);
  dark.set([30, 60, 90], 3);
  moved.set([30, 60, 90], 9);
  const { differences, distance } = comparePixels(dark, moved);
  assert.deepEqual([...differences], [0, 90, 0, 90, 0, 0]);
  assert.equal(distance, 180 / (6 * 255));
});

void test("top tiles use mean error, break ties in row-major order, and retain the whole-page mean", () => {
  const size = { width: 32, height: 18 };
  const black = Buffer.alloc(size.width * size.height * 3);
  const other = Buffer.from(black);
  for (let y = 0; y < size.height; y++)
    for (let x = 0; x < size.width; x++) {
      const tile = Math.floor(y / 2) * 16 + Math.floor(x / 2);
      other[3 * (y * size.width + x)] = tile === 143 ? 255 : tile < 15 ? 51 : 0;
    }
  const result = comparePage(black, other, size);
  assert.deepEqual(result.selectedTiles, [
    143,
    ...Array.from({ length: 14 }, (_, i) => i),
  ]);
  assert.ok(Math.abs(result.distance - (1 + 14 * 0.2) / 15) < 1e-14);
  assert.ok(Math.abs(result.wholePageDistance - 4 / 144) < 1e-14);
  assert.deepEqual(comparePage(other, black, size), result);
});

void test("odd dimensions include the last pixel and tiny pages select only nonempty tiles", () => {
  const size = { width: 17, height: 10 };
  const black = Buffer.alloc(17 * 10 * 3);
  const other = Buffer.from(black);
  other[other.length - 1] = 255;
  const odd = comparePage(black, other, size);
  assert.equal(odd.selectedTiles[0], 143);
  assert.equal(odd.distance, 0.25 / 15);
  assert.equal(odd.wholePageDistance, 1 / 170);
  const tiny = comparePage(
    black.subarray(0, 6),
    Buffer.from([0, 0, 0, 255, 0, 0]),
    { width: 1, height: 2 },
  );
  assert.deepEqual(tiny.selectedTiles, [1, 0]);
  assert.equal(tiny.distance, 0.5);
  assert.throws(
    () => comparePage(black, other, { width: 17, height: 11 }),
    /size/,
  );
});
