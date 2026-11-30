import assert from "node:assert/strict";
import { test } from "node:test";

import { comparePixels, drawComparison } from "@pptxbench/render-consistency";
import sharp from "sharp";

void test("the plate contains both rasters and the fixed-scale heatmap at the same coordinates", async () => {
  const left = Buffer.alloc(4 * 3);
  const right = Buffer.from([0, 255, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]);
  const measured = comparePixels(left, right);
  const image = await drawComparison({
    sample: "Coffee",
    page: 3,
    size: { width: 2, height: 2 },
    left: { label: "WPS 演示 | [Beta]", rgb: left },
    right: { label: "B 1", rgb: right },
    ...measured,
  });
  const { data, info } = await sharp(image)
    .removeAlpha()
    .raw()
    .toBuffer({ resolveWithObject: true });
  const green =
    data.findIndex(
      (_, i) =>
        i % 3 === 0 &&
        data[i] === 0 &&
        data[i + 1] === 255 &&
        data[i + 2] === 0,
    ) / 3;
  assert.ok(green >= 0);
  const x = green % info.width;
  const y = Math.floor(green / info.width);
  assert.ok(x >= info.width / 3 && x < (info.width * 2) / 3);
  const leftX = 20;
  const heatX = x + (x - leftX);
  const pixel = (col: number) =>
    Array.from(
      data.subarray((y * info.width + col) * 3, (y * info.width + col) * 3 + 3),
    );
  assert.deepEqual(pixel(leftX), [0, 0, 0]);
  assert.deepEqual(pixel(heatX), [255, 255, 255]);
  assert.deepEqual(pixel(heatX + 1), [0, 0, 0]);
  assert.equal(measured.distance, 0.25);
  await assert.rejects(
    drawComparison({
      sample: "Bad raster",
      page: 1,
      size: { width: 2, height: 2 },
      left: { label: "A", rgb: left },
      right: { label: "B", rgb: right },
      distance: 0,
      differences: Buffer.alloc(3),
    }),
    /length|size/i,
  );
});
