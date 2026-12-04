import { fileURLToPath } from "node:url";

import {
  createCanvas,
  GlobalFonts,
  PngFilter,
  type SKRSContext2D,
} from "@napi-rs/canvas";

import { tileGrid, tileBounds } from "./tiles.ts";

const fontPath = fileURLToPath(
  new URL("../assets/NotoSansSC-Regular.ttf", import.meta.url),
);
const font = "Pptxbench Figure";
const margin = 20;
const gap = 16;

type Panel = { label: string; rgb: Uint8Array };
type Figure = {
  title: string;
  size: { width: number; height: number };
  left: Panel;
  right: Panel;
  differences: Uint8Array;
  distance: number;
  wholePageDistance: number;
  selectedTiles: readonly number[];
};

// Break at grapheme boundaries so narrow columns preserve every input label.
function layoutLabel(
  context: SKRSContext2D,
  text: string,
  width: number,
  px: number,
) {
  const style = `${px}px "${font}"`;
  context.font = style;
  const lines: string[] = [];
  for (const paragraph of text.split(/\r\n|[\r\n]/u)) {
    let line = "";
    for (const { segment } of new Intl.Segmenter().segment(paragraph)) {
      if (line && context.measureText(line + segment).width > width) {
        lines.push(line);
        line = "";
      }
      line += segment;
    }
    lines.push(line);
  }
  const leading = Math.ceil(px * 1.45);
  return {
    lines,
    style,
    leading,
    height: lines.length * leading,
    width: Math.ceil(
      Math.max(...lines.map((line) => context.measureText(line).width)),
    ),
  };
}

function paintLabel(
  ctx: SKRSContext2D,
  label: ReturnType<typeof layoutLabel>,
  x: number,
  y: number,
) {
  ctx.fillStyle = "#161616";
  ctx.font = label.style;
  ctx.textBaseline = "top";
  label.lines.forEach((line, i) =>
    ctx.fillText(line, x, y + i * label.leading),
  );
}

/** Supply full-resolution RGB panels and one difference byte per pixel.
 * Each gray heatmap level is the same channel difference on every frame. */
export async function drawComparison(figure: Figure): Promise<Buffer> {
  const { width, height } = figure.size;
  const pixels = width * height;
  if (
    !Number.isSafeInteger(width) ||
    width < 1 ||
    !Number.isSafeInteger(height) ||
    height < 1 ||
    figure.left.rgb.length !== pixels * 3 ||
    figure.right.rgb.length !== pixels * 3 ||
    figure.differences.length !== pixels
  )
    throw new Error("Raster lengths must match the comparison size");
  if (!GlobalFonts.has(font) && !GlobalFonts.registerFromPath(fontPath, font))
    throw new Error("Cannot load the comparison font");

  const column = Math.max(360, width);
  const total = margin * 2 + 3 * column + 2 * gap;
  const scale = Math.max(1, Math.min(2.25, column / 720));
  const measure = createCanvas(1, 1).getContext("2d");
  const title = layoutLabel(
    measure,
    figure.title,
    total - margin * 2,
    Math.round(24 * scale),
  );
  const headings = [
    figure.left.label,
    figure.right.label,
    `Top ${figure.selectedTiles.length}: ${figure.distance.toFixed(4)}    Whole page: ${figure.wholePageDistance.toFixed(4)}`,
  ].map((value) => layoutLabel(measure, value, column, Math.round(18 * scale)));
  const low = layoutLabel(
    measure,
    "0 Identical",
    column,
    Math.round(15 * scale),
  );
  const high = layoutLabel(
    measure,
    "1 Max channel difference",
    column,
    Math.round(15 * scale),
  );
  const selectedLabel = layoutLabel(
    measure,
    "Selected tiles",
    column,
    Math.round(15 * scale),
  );
  const swatch = Math.round(10 * scale);
  const heatX = margin + 2 * (column + gap);
  const gradientWidth = Math.min(
    256,
    column - low.width - high.width - 2 * gap,
  );
  const legendX = heatX + column - high.width - gap - gradientWidth;
  const headingY = margin + title.height;
  const imageY = headingY + Math.max(...headings.map((h) => h.height)) + gap;
  const footerY = imageY + height + gap;
  const selectedRight = heatX + swatch + gap + selectedLabel.width;
  const legendY =
    selectedRight + gap <= legendX - gap - low.width
      ? footerY
      : footerY + selectedLabel.height + gap;
  const canvas = createCanvas(
    total,
    legendY + Math.max(low.height, high.height) + margin,
  );
  const ctx = canvas.getContext("2d");
  ctx.fillStyle = "#f6f6f6";
  ctx.fillRect(0, 0, canvas.width, canvas.height);
  paintLabel(ctx, title, margin, margin);
  const image = ctx.createImageData(width, height);
  for (const [index, source] of [
    figure.left.rgb,
    figure.right.rgb,
    figure.differences,
  ].entries()) {
    const x = margin + index * (column + gap);
    paintLabel(ctx, headings[index]!, x, headingY);
    for (let p = 0; p < pixels; p++) {
      const offset = index === 2 ? p : p * 3;
      image.data[p * 4] = source[offset]!;
      image.data[p * 4 + 1] = source[index === 2 ? offset : offset + 1]!;
      image.data[p * 4 + 2] = source[index === 2 ? offset : offset + 2]!;
      image.data[p * 4 + 3] = 255;
    }
    ctx.putImageData(image, x, imageY);
  }
  // Draw inside the heatmap only. Leave sub-three-pixel tiles readable at native size.
  const grid = tileGrid(figure.size);
  const outline = "#3ad6c6";
  ctx.strokeStyle = outline;
  for (const id of figure.selectedTiles) {
    const { left, top, right, bottom } = tileBounds(figure.size, grid, id);
    const width = right - left,
      height = bottom - top;
    if (Math.min(width, height) < 3) continue;
    const lineWidth = Math.min(width, height) >= 8 ? 2 : 1;
    ctx.lineWidth = lineWidth;
    ctx.strokeRect(
      heatX + left + lineWidth / 2,
      imageY + top + lineWidth / 2,
      width - lineWidth,
      height - lineWidth,
    );
  }
  ctx.lineWidth = 2;
  ctx.strokeRect(
    heatX + 1,
    footerY + (selectedLabel.height - swatch) / 2,
    swatch,
    swatch,
  );
  paintLabel(ctx, selectedLabel, heatX + swatch + gap, footerY);
  paintLabel(ctx, low, legendX - gap - low.width, legendY);
  const gradient = ctx.createLinearGradient(
    legendX,
    0,
    legendX + gradientWidth - 1,
    0,
  );
  gradient.addColorStop(0, "black");
  gradient.addColorStop(1, "white");
  ctx.fillStyle = gradient;
  ctx.fillRect(
    legendX,
    legendY + low.height / 4,
    gradientWidth,
    low.height / 2,
  );
  paintLabel(ctx, high, legendX + gradientWidth + gap, legendY);
  // Comparison figures use full-size panels. Skip PNG filtering to speed up lossless encoding.
  return canvas.encode("png", { compressionLevel: 1, filters: PngFilter.None });
}
