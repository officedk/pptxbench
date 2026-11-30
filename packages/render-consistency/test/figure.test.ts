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
  // The green source pixel uniquely locates the second panel. The third panel
  // must show its full-intensity delta, while the adjacent unchanged pixel is black.
  let green = -1;
  for (let i = 0; i < data.length; i += 3) {
    if (data[i] === 0 && data[i + 1] === 255 && data[i + 2] === 0) {
      green = i / 3;
      break;
    }
  }
  assert.ok(green >= 0);
  const y = Math.floor(green / info.width);
  const heatRow = data.subarray((green + 2) * 3, (y + 1) * info.width * 3);
  assert.ok(heatRow.includes(Buffer.from([255, 255, 255, 0, 0, 0])));
  assert.equal(measured.distance, 0.25);
});
