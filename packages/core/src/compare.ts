import { tileGrid, tileBounds, type Size } from "./tiles.ts";

/** Compare equal-sized, white-backed sRGB rasters. Each byte of the returned
 * plane is also the heatmap intensity, before any presentation color mapping. */
export function comparePixels(left: Uint8Array, right: Uint8Array) {
  if (!left.length || left.length !== right.length || left.length % 3 !== 0) {
    throw new Error("Expected two equally sized RGB rasters");
  }
  const differences = Buffer.allocUnsafe(left.length / 3);
  let sum = 0;
  for (let pixel = 0; pixel < differences.length; pixel++) {
    const offset = pixel * 3;
    const delta = Math.max(
      Math.abs(left[offset]! - right[offset]!),
      Math.abs(left[offset + 1]! - right[offset + 1]!),
      Math.abs(left[offset + 2]! - right[offset + 2]!),
    );
    differences[pixel] = delta;
    sum += delta;
  }
  return { differences, distance: sum / (255 * differences.length) };
}

/** Rank tiles by mean max-channel RGB error. Ties select earlier row-major IDs.
 * Each selected tile gets one vote, including on non-divisible canvas sizes. */
export function compareFrame(left: Uint8Array, right: Uint8Array, size: Size) {
  const grid = tileGrid(size);
  if (left.length !== size.width * size.height * 3)
    throw new Error("RGB raster length must match the frame size");
  const { differences, distance: wholePageDistance } = comparePixels(
    left,
    right,
  );
  const tiles = Array.from({ length: grid.rows * grid.columns }, (_, id) => {
    const bounds = tileBounds(size, grid, id);
    let sum = 0;
    for (let y = bounds.top; y < bounds.bottom; y++) {
      const row = y * size.width;
      for (let x = bounds.left; x < bounds.right; x++)
        sum += differences[row + x]!;
    }
    const area = (bounds.right - bounds.left) * (bounds.bottom - bounds.top);
    return { id, mean: sum / (255 * area) };
  });
  const selected = tiles
    .sort((a, b) => b.mean - a.mean || a.id - b.id)
    .slice(0, grid.selectedCount);
  return {
    differences,
    wholePageDistance,
    distance: selected.reduce((sum, t) => sum + t.mean, 0) / selected.length,
    selectedTiles: selected.map((t) => t.id),
  };
}
