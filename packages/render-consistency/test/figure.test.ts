import assert from "node:assert/strict";
import { test } from "node:test";

import { comparePage, drawComparison } from "@pptxbench/render-consistency";
import sharp from "sharp";

void test("a narrow comparison plate contains both originals and the low end of the Inferno scale", async () => {
  const size = { width: 2, height: 2 };
  const rgb = Uint8Array.from({ length: 12 }, () => 255);
  const measured = comparePage(rgb, rgb, size);
  const figure = {
    sample: "Coffee",
    page: 3,
    size,
    left: { label: "WPS 演示 | [Beta]".repeat(10), rgb },
    right: { label: "B 1", rgb },
    ...measured,
  };
  const image = await drawComparison(figure);
  const { data, info } = await sharp(image)
    .removeAlpha()
    .raw()
    .toBuffer({ resolveWithObject: true });
  assert.equal(info.width, 1152);
  const heatX = 772;
  const imageY = Array.from({ length: info.height }, (_, y) => y).find((y) => {
    const offset = (y * info.width + heatX) * 3;
    return data
      .subarray(offset, offset + 6)
      .equals(Buffer.from([11, 13, 19, 11, 13, 19]));
  });
  assert.ok(imageY !== undefined);
  for (const x of [20, 396]) {
    const offset: number = (imageY * info.width + x) * 3;
    assert.deepEqual(
      [...data.subarray(offset, offset + 6)],
      [255, 255, 255, 255, 255, 255],
    );
  }
  await assert.rejects(
    drawComparison({ ...figure, errorMap: new Float32Array(3) }),
    /length|size/i,
  );
});
