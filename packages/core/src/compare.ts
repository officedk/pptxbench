import { findHotspots, type Hotspot } from "./hotspots.ts";
import {
  orientationCellSize,
  precomputeFrame,
  type LabPlane,
} from "./sppd-frame.ts";
import { tileBounds, tileGrid, type Size } from "./tiles.ts";

const id = "sppd-v1";
const chromaScale = 2.2;
const aaRadiusPx = 1.15;
const pyramidWeights = [0.03, 0.06, 0.1, 0.14, 0.18, 0.2, 0.16, 0.13];
const weights = { fineAa: 0.15, orient: 0.45, pyramid: 0.4 } as const;
const fgMinFraction = 0.22;
const fgNormAlpha = 0.42;
const poolingExponent = 3;
const activityFloor = 0.012;

export type FrameComparison = {
  distance: number;
  /** Row-major perceptual error in [0, 1], before display color mapping. */
  errorMap: Float32Array;
  hotspots: Hotspot[];
};

/** Record the calibrated page metric and the grid used for this canvas. */
export function pageMetric(size: Size) {
  return {
    id,
    ...tileGrid(size),
    weights: { ...weights },
    fgNormAlpha,
    poolingExponent,
  };
}

/** The suite records the largest grid used along each axis. Its sample
 * reports retain the actual canvas-specific grid. */
export function suitePageMetric(sizes: readonly Size[]) {
  const largest = { width: 0, height: 0 };
  for (const { width, height } of sizes) {
    largest.width = Math.max(largest.width, width);
    largest.height = Math.max(largest.height, height);
  }
  return pageMetric(largest);
}

/** Symmetric fractional Birchfield–Tomasi difference between two 3×3 envelopes. */
function envelopeDifference(
  first: Float32Array,
  second: Float32Array,
  { width, height }: Size,
  alpha: number,
): Float32Array {
  const fraction = Math.max(0, Math.min(1, alpha));
  const difference = new Float32Array(first.length);
  for (let y = 0; y < height; y++) {
    const minY = Math.max(0, y - 1);
    const maxY = Math.min(height - 1, y + 1);
    for (let x = 0; x < width; x++) {
      const i = y * width + x;
      const a = first[i]!;
      const b = second[i]!;
      if (a === b) continue;
      // Only the lower value can be below the opposite envelope, and vice versa.
      const minX = Math.max(0, x - 1);
      const maxX = Math.min(width - 1, x + 1);
      let min = Math.max(a, b);
      let max = Math.min(a, b);
      const upper = a > b ? first : second;
      const lower = a > b ? second : first;
      for (let ny = minY; ny <= maxY; ny++) {
        const row = ny * width;
        for (let nx = minX; nx <= maxX; nx++) {
          const index = row + nx;
          if (upper[index]! < min) min = upper[index]!;
          if (lower[index]! > max) max = lower[index]!;
        }
      }
      const low = Math.min(a, b);
      const high = Math.max(a, b);
      const upperBound = low + fraction * (max - low);
      const lowerBound = high - fraction * (high - min);
      difference[i] =
        0.5 * (Math.max(0, high - upperBound) + Math.max(0, lowerBound - low));
    }
  }
  return difference;
}

function labDifference(
  left: LabPlane,
  right: LabPlane,
  alpha: number,
  channelError: (delta: number) => number,
) {
  const lightness = envelopeDifference(
    left.lightness,
    right.lightness,
    left,
    alpha,
  );
  const a = envelopeDifference(left.a, right.a, left, alpha);
  const b = envelopeDifference(left.b, right.b, left, alpha);
  for (let i = 0; i < lightness.length; i++) {
    const dl = lightness[i]!;
    const da = chromaScale * a[i]!;
    const db = chromaScale * b[i]!;
    if (dl || da || db) lightness[i] = channelError(Math.hypot(dl, da, db));
  }
  return lightness;
}

type PreparedFrame = ReturnType<typeof precomputeFrame>;

function orientationDifference(
  left: PreparedFrame["orientation"],
  right: PreparedFrame["orientation"],
) {
  const alpha = aaRadiusPx / orientationCellSize;
  const gradients = left.gradients.map((gradient, i) =>
    envelopeDifference(gradient, right.gradients[i]!, left, alpha),
  );
  const active = new Uint8Array(left.activity.length);
  const difference = new Float32Array(active.length);
  for (let i = 0; i < difference.length; i++) {
    const vector = Math.hypot(
      gradients[0]![i]!,
      gradients[1]![i]!,
      gradients[2]![i]!,
      gradients[3]![i]!,
    );
    const maxActivity = Math.max(left.activity[i]!, right.activity[i]!);
    const isActive = maxActivity > activityFloor;
    const style = isActive ? vector / (maxActivity + 0.04) : 0;
    active[i] = Number(isActive);
    difference[i] = Math.min(
      1,
      2.2 * Math.max(0, vector - 0.0025) + 0.5 * Math.max(0, style - 0.065),
    );
  }
  return { difference, active };
}

function comparePrepared(
  left: PreparedFrame,
  right: PreparedFrame,
  size: Size,
  grid: ReturnType<typeof tileGrid>,
): FrameComparison {
  const { width, height } = size;
  const errorMap = new Float32Array(width * height);
  const fine = labDifference(
    left.lab,
    right.lab,
    1,
    (delta) => Math.min(1, delta) ** 0.85,
  );

  const { difference: orient, active } = orientationDifference(
    left.orientation,
    right.orientation,
  );
  const pyramid = pyramidWeights.map((weight, level) => {
    const plane = left.pyramid[level]!;
    const scale = 2 ** (level + 1);
    const difference = labDifference(
      plane,
      right.pyramid[level]!,
      aaRadiusPx / scale,
      (delta) => Math.min(1, delta * 1.25),
    );
    return {
      columns: Int32Array.from({ length: width }, (_, x) =>
        Math.min(plane.width - 1, Math.floor(x / scale)),
      ),
      rows: Int32Array.from(
        { length: height },
        (_, y) =>
          Math.min(plane.height - 1, Math.floor(y / scale)) * plane.width,
      ),
      difference,
      weight,
    };
  });

  const tileCount = grid.columns * grid.rows;
  let pooled = 0;
  for (let tile = 0; tile < tileCount; tile++) {
    const bounds = tileBounds(size, grid, tile);
    const area = (bounds.right - bounds.left) * (bounds.bottom - bounds.top);
    let fineSum = 0;
    let orientSum = 0;
    let pyramidSum = 0;
    let activePixels = 0;
    for (let y = bounds.top; y < bounds.bottom; y++) {
      const orientRow =
        Math.floor(y / orientationCellSize) * left.orientation.width;
      const row = y * width;
      for (let x = bounds.left; x < bounds.right; x++) {
        const pixel = row + x;
        const cell = orientRow + Math.floor(x / orientationCellSize);
        let spatialError = 0;
        for (const level of pyramid) {
          spatialError +=
            level.weight *
            level.difference[level.rows[y]! + level.columns[x]!]!;
        }
        fineSum += fine[pixel]!;
        orientSum += orient[cell]!;
        pyramidSum += spatialError;
        activePixels += active[cell]!;
        errorMap[pixel] = Math.min(
          1,
          weights.fineAa * fine[pixel]! +
            weights.orient * orient[cell]! +
            weights.pyramid * spatialError,
        );
      }
    }
    const foreground = Math.max(fgMinFraction, activePixels / area);
    const raw =
      (weights.fineAa * fineSum +
        weights.orient * orientSum +
        weights.pyramid * pyramidSum) /
      area;
    pooled += Math.min(1, raw / foreground ** fgNormAlpha) ** poolingExponent;
  }
  return {
    distance: Math.cbrt(pooled / tileCount),
    errorMap,
    hotspots: findHotspots(errorMap, size),
  };
}

/** Reuse the SPPD precomputation of frames passed to this comparator. Each
 * argument is a packed, white-backed sRGB raster that must stay immutable for
 * the lifetime of the comparator. */
export function createFrameComparator({ width, height }: Size) {
  const size = { width, height };
  const grid = tileGrid(size);
  const expected = width * height * 3;
  const cache = new WeakMap<Uint8Array, PreparedFrame>();
  function prepare(rgb: Uint8Array) {
    let prepared = cache.get(rgb);
    if (!prepared) {
      prepared = precomputeFrame(rgb, size, pyramidWeights.length);
      cache.set(rgb, prepared);
    }
    return prepared;
  }
  return (left: Uint8Array, right: Uint8Array): FrameComparison => {
    if (left.length !== expected || right.length !== expected)
      throw new Error("RGB raster length must match the frame size");
    if (left === right) {
      return {
        distance: 0,
        errorMap: new Float32Array(expected / 3),
        hotspots: [],
      };
    }
    return comparePrepared(prepare(left), prepare(right), size, grid);
  };
}

/** Measure the perceptual page distance between two equally sized sRGB rasters. */
export function compareFrame(left: Uint8Array, right: Uint8Array, size: Size) {
  return createFrameComparator(size)(left, right);
}
