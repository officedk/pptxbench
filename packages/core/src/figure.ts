import { fileURLToPath } from "node:url";

import {
  createCanvas,
  GlobalFonts,
  PngFilter,
  type SKRSContext2D,
} from "@napi-rs/canvas";

import type { Hotspot } from "./hotspots.ts";
import type { Size } from "./tiles.ts";

const fontPath = fileURLToPath(
  new URL("../assets/NotoSansSC-Regular.ttf", import.meta.url),
);
const font = "Pptxbench Figure";
const margin = 20;
const gap = 16;
const outline = "#38bdf8";
const infernoAnchors = [
  [0, 11, 13, 19],
  [0.16, 58, 15, 99],
  [0.36, 140, 35, 105],
  [0.58, 217, 78, 53],
  [0.8, 250, 164, 18],
  [1, 252, 255, 168],
] as const;

const inferno = new Uint8Array(256 * 3);
for (let i = 0, stop = 1; i < 256; i++) {
  const value = i / 255;
  while (value > infernoAnchors[stop]![0]) stop++;
  const [start, r0, g0, b0] = infernoAnchors[stop - 1]!;
  const [end, r1, g1, b1] = infernoAnchors[stop]!;
  const position = (value - start) / (end - start);
  inferno[i * 3] = Math.round(r0 + position * (r1 - r0));
  inferno[i * 3 + 1] = Math.round(g0 + position * (g1 - g0));
  inferno[i * 3 + 2] = Math.round(b0 + position * (b1 - b0));
}

function heatColor(error: number) {
  const heat = Math.min(1, Math.max(0, error - 0.008) * 1.65) ** 0.68;
  return Math.round(heat * 255) * 3;
}

type Panel = { label: string; rgb: Uint8Array };
type Figure = {
  title: string;
  size: Size;
  left: Panel;
  right: Panel;
  errorMap: Float32Array;
  distance: number;
  hotspots: readonly Hotspot[];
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

/** Draw full-size RGB panels alongside the SPPD error plane and hotspot bounds. */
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
    figure.errorMap.length !== pixels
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
    `Page distance: ${figure.distance.toFixed(4)}`,
  ].map((value) => layoutLabel(measure, value, column, Math.round(18 * scale)));
  const footerFont = Math.round(15 * scale);
  const low = layoutLabel(measure, "0 Identical", column / 3, footerFont);
  const high = layoutLabel(
    measure,
    "1 Perceptual error",
    column / 2,
    footerFont,
  );
  const hotspotLabel = layoutLabel(
    measure,
    `Hotspot regions (${figure.hotspots.length})`,
    column,
    footerFont,
  );
  const swatch = Math.round(10 * scale);
  const heatX = margin + 2 * (column + gap);
  const gradientWidth = Math.min(
    256,
    column - low.width - high.width - 2 * gap,
  );
  const legendX = total - margin - high.width - gap - gradientWidth;
  const headingY = margin + title.height;
  const imageY = headingY + Math.max(...headings.map((h) => h.height)) + gap;
  const footerY = imageY + height + gap;
  const canvas = createCanvas(
    total,
    footerY + Math.max(low.height, high.height, hotspotLabel.height) + margin,
  );
  const ctx = canvas.getContext("2d");
  ctx.fillStyle = "#f6f6f6";
  ctx.fillRect(0, 0, canvas.width, canvas.height);
  paintLabel(ctx, title, margin, margin);
  const image = ctx.createImageData(width, height);
  for (const [index, panel] of [figure.left, figure.right].entries()) {
    const x = margin + index * (column + gap);
    paintLabel(ctx, headings[index]!, x, headingY);
    for (let p = 0; p < pixels; p++) {
      image.data[p * 4] = panel.rgb[p * 3]!;
      image.data[p * 4 + 1] = panel.rgb[p * 3 + 1]!;
      image.data[p * 4 + 2] = panel.rgb[p * 3 + 2]!;
      image.data[p * 4 + 3] = 255;
    }
    ctx.putImageData(image, x, imageY);
  }
  paintLabel(ctx, headings[2]!, heatX, headingY);
  for (let p = 0; p < pixels; p++) {
    const offset = heatColor(figure.errorMap[p]!);
    image.data[p * 4] = inferno[offset]!;
    image.data[p * 4 + 1] = inferno[offset + 1]!;
    image.data[p * 4 + 2] = inferno[offset + 2]!;
  }
  ctx.putImageData(image, heatX, imageY);

  ctx.strokeStyle = outline;
  ctx.fillStyle = outline;
  for (const { left, top, right, bottom } of figure.hotspots) {
    const width = right - left;
    const height = bottom - top;
    if (Math.min(width, height) < 3) {
      ctx.fillRect(heatX + left, imageY + top, width, height);
      continue;
    }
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
    margin + 1,
    footerY + (hotspotLabel.leading - swatch) / 2,
    swatch,
    swatch,
  );
  paintLabel(ctx, hotspotLabel, margin + swatch + gap, footerY);
  paintLabel(ctx, low, legendX - gap - low.width, footerY);
  for (let x = 0; x < gradientWidth; x++) {
    const i = Math.round((x / (gradientWidth - 1)) * 255) * 3;
    ctx.fillStyle = `rgb(${inferno[i]}, ${inferno[i + 1]}, ${inferno[i + 2]})`;
    ctx.fillRect(legendX + x, footerY + low.leading / 4, 1, low.leading / 2);
  }
  paintLabel(ctx, high, legendX + gradientWidth + gap, footerY);
  // Comparison figures use full-size panels. Skip PNG filtering to speed up lossless encoding.
  return canvas.encode("png", { compressionLevel: 1, filters: PngFilter.None });
}
