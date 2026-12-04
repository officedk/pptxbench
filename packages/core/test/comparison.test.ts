import assert from "node:assert/strict";
import { test } from "node:test";

import {
  compareFrame,
  createFrameComparator,
  drawComparison,
} from "@pptxbench/core";
import sharp from "sharp";

void test("equal white frames have zero distance and no hotspots", () => {
  const size = { width: 3, height: 2 };
  const white = new Uint8Array(size.width * size.height * 3).fill(255);
  const result = compareFrame(white, white.slice(), size);
  assert.equal(result.distance, 0);
  assert.deepEqual(result.hotspots, []);
});

void test("a connected defect is highlighted on a full-size Inferno panel", async () => {
  const size = { width: 128, height: 72 };
  const white = new Uint8Array(size.width * size.height * 3).fill(255);
  const changed = white.slice();
  for (let y = 8; y < 48; y++) {
    changed.fill(0, (y * size.width + 48) * 3, (y * size.width + 112) * 3);
  }
  const result = compareFrame(white, changed, size);
  assert.equal(result.hotspots.length, 1);
  const bounds = result.hotspots[0]!;
  assert.ok(bounds.left <= 48 && bounds.right >= 112);
  assert.ok(bounds.top <= 8 && bounds.bottom >= 48);

  const image = await drawComparison({
    title: "Connected defect",
    size,
    left: { label: "Original", rgb: white },
    right: { label: "Changed", rgb: changed },
    ...result,
  });
  const { data, info } = await sharp(image)
    .removeAlpha()
    .raw()
    .toBuffer({ resolveWithObject: true });
  assert.ok(info.width >= 3 * size.width);
  assert.ok(info.height > size.height);
  let containsOutline = false;
  for (
    let x = Math.floor((2 * info.width) / 3);
    x < info.width && !containsOutline;
    x++
  ) {
    for (let y = 0; y < info.height; y++) {
      const i = (y * info.width + x) * 3;
      if (data[i] === 0x38 && data[i + 1] === 0xbd && data[i + 2] === 0xf8) {
        containsOutline = true;
        break;
      }
    }
  }
  assert.ok(containsOutline);
});

const slide = { width: 512, height: 288 };

function drawRect(
  frame: Uint8Array,
  x: number,
  y: number,
  width: number,
  height: number,
  color: [number, number, number],
) {
  for (let row = y; row < y + height; row++) {
    for (let col = x; col < x + width; col++) {
      frame.set(color, (row * slide.width + col) * 3);
    }
  }
}

function slideFrame({
  shift = 0,
  serif = true,
  accent = [35, 98, 146],
  chart = true,
}: {
  shift?: number;
  serif?: boolean;
  accent?: [number, number, number];
  chart?: boolean;
} = {}) {
  const frame = new Uint8Array(slide.width * slide.height * 3).fill(255);
  // A title made of bitmap glyphs gives reproducible serif changes without
  // depending on fonts installed on the machine running the test.
  for (let x = 36; x < 252; x += 36) {
    drawRect(frame, x + 11, 38, serif ? 7 : 11, 45, [24, 33, 50]);
    drawRect(frame, x, 38, serif ? 30 : 33, serif ? 6 : 10, [24, 33, 50]);
    if (serif) drawRect(frame, x + 4, 77, 21, 6, [24, 33, 50]);
  }
  if (chart) {
    drawRect(frame, 36 + shift, 238, 323, 3, [24, 33, 50]);
    drawRect(frame, 64 + shift, 185, 48, 53, accent);
    drawRect(frame, 135 + shift, 151, 57, 87, accent);
    drawRect(frame, 229 + shift, 117, 38, 121, accent);
  }
  return frame;
}

void test("page distance is symmetric and strictly increases with element offset", () => {
  const compare = createFrameComparator(slide);
  function rectangle(shift: number) {
    const frame = new Uint8Array(slide.width * slide.height * 3).fill(255);
    drawRect(frame, 64 + shift, 100, 144, 95, [32, 32, 32]);
    return frame;
  }
  const original = rectangle(0);
  const distances = [1, 4, 16, 48, 64].map(
    (shift) => compare(original, rectangle(shift)).distance,
  );
  let previous = 0;
  for (const current of distances) {
    assert.ok(
      current > previous,
      `Expected increasing distances, got ${distances.join(", ")}`,
    );
    previous = current;
  }
  const changed = rectangle(64);
  assert.deepEqual(compare(original, changed), compare(changed, original));
});

void test("one-pixel edge gamma variation scores below glyph, color, missing chart, and displacement defects", () => {
  const compare = createFrameComparator(slide);
  const original = slideFrame();
  const variation = original.slice();
  for (let y = 1; y < slide.height - 1; y++) {
    for (let x = 1; x < slide.width - 1; x++) {
      const i = (y * slide.width + x) * 3;
      if (
        original[i] === original[i - 3] &&
        original[i] === original[i + 3] &&
        original[i] === original[i - slide.width * 3] &&
        original[i] === original[i + slide.width * 3]
      )
        continue;
      for (let c = 0; c < 3; c++) {
        variation[i + c] = Math.round(255 * (original[i + c]! / 255) ** 0.92);
      }
    }
  }
  const noise = compare(original, variation);
  assert.ok(noise.distance > 0);
  assert.deepEqual(noise.hotspots, []);
  for (const defect of [
    slideFrame({ serif: false }),
    slideFrame({ accent: [199, 56, 62] }),
    slideFrame({ chart: false }),
    slideFrame({ shift: 48 }),
  ]) {
    assert.ok(noise.distance < compare(original, defect).distance);
  }
});

void test("a missing cover title on an otherwise blank slide still has a substantial distance", () => {
  const white = new Uint8Array(slide.width * slide.height * 3).fill(255);
  const title = slideFrame({ chart: false });
  const result = compareFrame(title, white, slide);
  assert.ok(result.distance > 0.03, `Title distance was ${result.distance}`);
});

void test("the last pixel contributes on odd and tiny canvases", () => {
  for (const size of [
    { width: 17, height: 10 },
    { width: 1, height: 2 },
    { width: 3, height: 1 },
  ]) {
    const white = new Uint8Array(size.width * size.height * 3).fill(255);
    const changed = white.slice();
    changed.fill(0, changed.length - 3);
    const result = compareFrame(white, changed, size);
    assert.equal(result.errorMap.length, size.width * size.height);
    assert.ok(result.errorMap.at(-1)! > 0);
    assert.ok(result.distance > 0 && result.distance <= 1);
    assert.throws(
      () => compareFrame(white.subarray(3), changed, size),
      /length/u,
    );
  }
});
