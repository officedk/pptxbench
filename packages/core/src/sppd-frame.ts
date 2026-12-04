import type { Size } from "./tiles.ts";

export const orientationCellSize = 8;

type Lab = { lightness: Float32Array; a: Float32Array; b: Float32Array };
export type LabPlane = Lab & Size;
type Orientation = Size & {
  gradients: readonly [Float32Array, Float32Array, Float32Array, Float32Array];
  activity: Float32Array;
};

const linearSrgb = Float32Array.from({ length: 256 }, (_, i) => {
  const c = i / 255;
  return c <= 0.04045 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4;
});

function toOklab(rgb: Uint8Array, size: Size): LabPlane {
  const length = size.width * size.height;
  const lightness = new Float32Array(length);
  const a = new Float32Array(length);
  const b = new Float32Array(length);
  for (let i = 0, offset = 0; i < length; i++, offset += 3) {
    const r = linearSrgb[rgb[offset]!]!;
    const g = linearSrgb[rgb[offset + 1]!]!;
    const blue = linearSrgb[rgb[offset + 2]!]!;
    const l = Math.cbrt(
      0.4122214708 * r + 0.5363325363 * g + 0.0514459929 * blue,
    );
    const m = Math.cbrt(
      0.2119034982 * r + 0.6806995451 * g + 0.1073969566 * blue,
    );
    const s = Math.cbrt(
      0.0883024619 * r + 0.2817188376 * g + 0.6299787005 * blue,
    );
    lightness[i] = 0.2104542553 * l + 0.793617785 * m - 0.0040720468 * s;
    a[i] = 1.9779984951 * l - 2.428592205 * m + 0.4505937099 * s;
    b[i] = 0.0259040371 * l + 0.7827717662 * m - 0.808675766 * s;
  }
  return { ...size, lightness, a, b };
}

function orientation(frame: LabPlane): Orientation {
  const { width, height, lightness } = frame;
  const cell = orientationCellSize;
  const columns = Math.ceil(width / cell);
  const rows = Math.ceil(height / cell);
  const activity = new Float32Array(columns * rows);
  const horizontal = new Float32Array(activity.length);
  const vertical = new Float32Array(activity.length);
  const diagonalDown = new Float32Array(activity.length);
  const diagonalUp = new Float32Array(activity.length);

  for (let cy = 0; cy < rows; cy++) {
    const top = cy * cell;
    const bottom = Math.min(height, top + cell);
    for (let cx = 0; cx < columns; cx++) {
      const left = cx * cell;
      const right = Math.min(width, left + cell);
      const area = (right - left) * (bottom - top);
      let h = 0;
      let v = 0;
      let down = 0;
      let up = 0;
      for (let y = top; y < bottom; y++) {
        const row = y * width;
        const prevRow = Math.max(0, y - 1) * width;
        const nextRow = Math.min(height - 1, y + 1) * width;
        for (let x = left; x < right; x++) {
          const prevX = Math.max(0, x - 1);
          const nextX = Math.min(width - 1, x + 1);
          h +=
            0.5 * Math.abs(lightness[row + nextX]! - lightness[row + prevX]!);
          v +=
            0.5 * Math.abs(lightness[nextRow + x]! - lightness[prevRow + x]!);
          down +=
            0.5 *
            Math.SQRT1_2 *
            Math.abs(lightness[nextRow + nextX]! - lightness[prevRow + prevX]!);
          up +=
            0.5 *
            Math.SQRT1_2 *
            Math.abs(lightness[nextRow + prevX]! - lightness[prevRow + nextX]!);
        }
      }
      const i = cy * columns + cx;
      horizontal[i] = h / area;
      vertical[i] = v / area;
      diagonalDown[i] = down / area;
      diagonalUp[i] = up / area;
      activity[i] = (v + h + down + up) / area;
    }
  }
  return {
    width: columns,
    height: rows,
    gradients: [horizontal, vertical, diagonalDown, diagonalUp],
    activity,
  };
}

function downsample(frame: LabPlane): LabPlane {
  // Use complete 2×2 cells as in the calibrated metric. During comparison an
  // unmatched trailing pixel uses the last cell at that scale.
  const width = Math.max(1, Math.floor(frame.width / 2));
  const height = Math.max(1, Math.floor(frame.height / 2));
  const lightness = new Float32Array(width * height);
  const a = new Float32Array(width * height);
  const b = new Float32Array(width * height);
  for (let y = 0; y < height; y++) {
    const row = y * 2 * frame.width;
    const nextRow = Math.min(frame.height - 1, y * 2 + 1) * frame.width;
    for (let x = 0; x < width; x++) {
      const left = x * 2;
      const right = Math.min(frame.width - 1, left + 1);
      const tl = row + left;
      const tr = row + right;
      const bl = nextRow + left;
      const br = nextRow + right;
      const target = y * width + x;
      lightness[target] =
        (frame.lightness[tl]! +
          frame.lightness[tr]! +
          frame.lightness[bl]! +
          frame.lightness[br]!) *
        0.25;
      a[target] =
        (frame.a[tl]! + frame.a[tr]! + frame.a[bl]! + frame.a[br]!) * 0.25;
      b[target] =
        (frame.b[tl]! + frame.b[tr]! + frame.b[bl]! + frame.b[br]!) * 0.25;
    }
  }
  return { width, height, lightness, a, b };
}

export function precomputeFrame(rgb: Uint8Array, size: Size, levels: number) {
  const lab = toOklab(rgb, size);
  const pyramid: LabPlane[] = [];
  let image = lab;
  for (let level = 0; level < levels; level++) {
    image = downsample(image);
    pyramid.push(image);
  }
  return { lab, orientation: orientation(lab), pyramid };
}
