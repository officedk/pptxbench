export type Size = { width: number; height: number };

/** Scale the grid to the canvas. Small images use only nonempty tiles. */
export function tileGrid({ width, height }: Size) {
  if (
    !Number.isSafeInteger(width) ||
    width < 1 ||
    !Number.isSafeInteger(height) ||
    height < 1
  )
    throw new Error("Expected positive integer raster dimensions");
  const columns = Math.min(16, width);
  const rows = Math.min(9, height);
  return { columns, rows, selectedCount: Math.min(15, columns * rows) };
}

/** Row-major tile IDs and half-open pixel bounds partition even odd-sized canvases. */
export function tileBounds(
  size: Size,
  grid: ReturnType<typeof tileGrid>,
  id: number,
) {
  const column = id % grid.columns;
  const row = Math.floor(id / grid.columns);
  const left = Math.floor((column * size.width) / grid.columns);
  const top = Math.floor((row * size.height) / grid.rows);
  const right = Math.floor(((column + 1) * size.width) / grid.columns);
  const bottom = Math.floor(((row + 1) * size.height) / grid.rows);
  return { left, top, right, bottom };
}
