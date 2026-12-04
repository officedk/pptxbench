import assert from "node:assert/strict";
import { test } from "node:test";

import { compareGroups, comparePage } from "@pptxbench/render-consistency";

void test("pairs by original slide number and leaves empty intersections unscored", () => {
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

void test("comparePage measures a strong contrast and provides a bounded hotspot", () => {
  const size = { width: 1, height: 1 };
  const white = new Uint8Array([255, 255, 255]);
  const black = new Uint8Array(3);
  const result = comparePage(white, black, size);
  assert.equal(result.distance, 1);
  assert.deepEqual(result.hotspots, [{ left: 0, top: 0, right: 1, bottom: 1 }]);
});
