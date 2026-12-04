import type { Size } from "./tiles.ts";

export type Hotspot = {
  /** Inclusive coordinates in the source raster. */
  left: number;
  top: number;
  /** Exclusive coordinates in the source raster. */
  right: number;
  bottom: number;
};

export const maxHotspots = 6;
const block = 16;
const padding = 6;

export function findHotspots(
  errorMap: Float32Array,
  { width, height }: Size,
): Hotspot[] {
  const columns = Math.ceil(width / block);
  const rows = Math.ceil(height / block);
  const count = columns * rows;
  const seeds = new Float32Array(count);
  const active = new Uint8Array(count);
  for (let by = 0; by < rows; by++) {
    const y0 = by * block;
    const y1 = Math.min(height, y0 + block);
    for (let bx = 0; bx < columns; bx++) {
      const x0 = bx * block;
      const x1 = Math.min(width, x0 + block);
      let sum = 0;
      let peak = 0;
      for (let y = y0; y < y1; y++) {
        for (let x = x0; x < x1; x++) {
          const error = errorMap[y * width + x]!;
          sum += error;
          if (error > peak) peak = error;
        }
      }
      const mean = Math.fround(sum / ((x1 - x0) * (y1 - y0)));
      if (mean < 0.055 || peak < 0.18) continue;
      seeds[by * columns + bx] = mean;
      // Bridge nearby mismatches within a single title or drawing.
      for (let y = Math.max(0, by - 1); y <= Math.min(rows - 1, by + 1); y++) {
        for (
          let x = Math.max(0, bx - 1);
          x <= Math.min(columns - 1, bx + 1);
          x++
        )
          active[y * columns + x] = 1;
      }
    }
  }

  const regions: { bounds: Hotspot; energy: number }[] = [];
  for (let i = 0; i < count; i++) {
    if (!active[i]) continue;
    const pending = [i];
    active[i] = 0;
    let left = columns;
    let top = rows;
    let right = 0;
    let bottom = 0;
    let seedCount = 0;
    let energy = 0;
    let peakMean = 0;
    while (pending.length > 0) {
      const index = pending.pop()!;
      const bx = index % columns;
      const by = Math.floor(index / columns);
      const seed = seeds[index]!;
      if (seed) {
        seedCount++;
        energy += seed;
        peakMean = Math.max(peakMean, seed);
        left = Math.min(left, bx);
        top = Math.min(top, by);
        right = Math.max(right, bx + 1);
        bottom = Math.max(bottom, by + 1);
      }
      for (let y = Math.max(0, by - 1); y <= Math.min(rows - 1, by + 1); y++) {
        for (
          let x = Math.max(0, bx - 1);
          x <= Math.min(columns - 1, bx + 1);
          x++
        ) {
          const neighbor = y * columns + x;
          if (active[neighbor]) {
            active[neighbor] = 0;
            pending.push(neighbor);
          }
        }
      }
    }
    if (seedCount >= 2 || peakMean >= 0.11) {
      regions.push({
        bounds: {
          left: Math.max(0, left * block - padding),
          top: Math.max(0, top * block - padding),
          right: Math.min(width, right * block + padding),
          bottom: Math.min(height, bottom * block + padding),
        },
        energy,
      });
    }
  }
  regions.sort(
    (a, b) =>
      b.energy - a.energy ||
      a.bounds.top - b.bounds.top ||
      a.bounds.left - b.bounds.left,
  );
  return regions.slice(0, maxHotspots).map(({ bounds }) => bounds);
}
