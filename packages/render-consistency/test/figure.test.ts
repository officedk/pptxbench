import assert from "node:assert/strict";
import { test } from "node:test";

import { comparePage, drawComparison } from "@pptxbench/render-consistency";
import sharp from "sharp";

void test("the plate contains both rasters and the fixed-scale heatmap at the same coordinates", async () => {
  const left = Buffer.alloc(4 * 3);
  const right = Buffer.from([0, 255, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]);
  const measured = comparePage(left, right, { width: 2, height: 2 });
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
      ...measured,
      differences: Buffer.alloc(3),
    }),
    /length|size/i,
  );
});

void test("the heatmap outlines the measured tiles at their original positions", async () => {
  const size = { width: 64, height: 36 };
  const left = Buffer.alloc(64 * 36 * 3);
  const right = Buffer.from(left);
  for (let y = 32; y < 36; y++)
    for (let x = 60; x < 64; x++) right[(64 * y + x) * 3 + 1] = 255;
  const result = comparePage(left, right, size);
  const image = await drawComparison({
    sample: "Tile positions",
    page: 1,
    size,
    left: { label: "A", rgb: left },
    right: { label: "B", rgb: right },
    ...result,
  });
  const { data, info } = await sharp(image)
    .removeAlpha()
    .raw()
    .toBuffer({ resolveWithObject: true });
  const green = data.findIndex(
    (_, i) =>
      i % 3 === 0 && data[i] === 0 && data[i + 1] === 255 && data[i + 2] === 0,
  );
  assert.ok(green >= 0);
  const firstGreen = green / 3;
  const imageY = Math.floor(firstGreen / info.width) - 32;
  const middleX = (firstGreen % info.width) - 60;
  const heatX = middleX + (middleX - 20);
  const pixel = (x: number, y: number) =>
    Array.from(
      data.subarray(
        3 * ((imageY + y) * info.width + heatX + x),
        3 * ((imageY + y) * info.width + heatX + x) + 3,
      ),
    );
  const outline = [58, 214, 198];
  assert.deepEqual(pixel(60, 32), outline);
  assert.deepEqual(pixel(61, 33), [255, 255, 255]);
  assert.deepEqual(pixel(52, 0), outline);
  assert.deepEqual(pixel(56, 0), [0, 0, 0]);
  const footer = data.subarray((imageY + size.height) * info.width * 3);
  const swatch = footer.findIndex(
    (r, i) =>
      i % 3 === 0 &&
      r === outline[0] &&
      footer[i + 1] === outline[1] &&
      footer[i + 2] === outline[2],
  );
  assert.ok(swatch >= 0);
  assert.equal((swatch / 3) % info.width, heatX);
});
