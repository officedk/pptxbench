import assert from "node:assert/strict";
import { test } from "node:test";

import { comparePixels } from "@pptxbench/render-consistency";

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
  const pairs = compareGroups({ groups, pages: [1, 3] });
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
