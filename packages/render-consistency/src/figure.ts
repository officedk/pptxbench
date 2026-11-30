import { fileURLToPath } from "node:url";

import sharp from "sharp";
import type { OverlayOptions } from "sharp";

const fontfile = fileURLToPath(
  new URL("../assets/NotoSansSC-Regular.ttf", import.meta.url),
);
const margin = 20;
const gap = 16;

type Panel = { label: string; rgb: Buffer };
type Figure = {
  sample: string;
  page: number;
  size: { width: number; height: number };
  left: Panel;
  right: Panel;
  differences: Buffer;
  distance: number;
};

// Pango consumes markup, while case and engine labels are literal user input.
function label(value: string, width: number, points: number) {
  const text = value
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;");
  return sharp({
    text: {
      text,
      width,
      font: "Noto Sans SC " + points,
      fontfile,
      rgba: true,
      wrap: "word-char",
      dpi: 72,
    },
  })
    .png()
    .toBuffer({ resolveWithObject: true });
}

/** Keep every source pixel at its native resolution and map the difference byte
 * directly to the same grey value on every plate, including the legend. */
export async function drawComparison(figure: Figure): Promise<Buffer> {
  const { width, height } = figure.size;
  const column = Math.max(360, width);
  const total = margin * 2 + column * 3 + gap * 2;
  const title = await label(
    figure.sample + " · Slide " + figure.page,
    total - 2 * margin,
    24,
  );
  const headings = await Promise.all([
    label(figure.left.label, column, 18),
    label(figure.right.label, column, 18),
    label("Max |ΔRGB| / 255 · Mean " + figure.distance.toFixed(5), column, 18),
  ]);
  const headingY = margin + title.info.height + gap;
  const imageY =
    headingY + Math.max(...headings.map((h) => h.info.height)) + gap;
  const footerY = imageY + height + gap;
  const low = await label("0 · Identical", column, 15);
  const high = await label("1 · Max channel difference", column, 15);
  const x = (index: number) => margin + index * (column + gap);
  const heat = Buffer.allocUnsafe(width * height * 3);
  for (const [i, value] of figure.differences.entries())
    heat.fill(value, i * 3, i * 3 + 3);
  const legend = Buffer.allocUnsafe(256 * 12 * 3);
  for (let i = 0; i < legend.length; i += 3)
    legend.fill((i / 3) % 256, i, i + 3);
  const overlays: OverlayOptions[] = [
    { input: title.data, left: margin, top: margin },
  ];
  for (const [index, raster] of [
    figure.left.rgb,
    figure.right.rgb,
    heat,
  ].entries()) {
    overlays.push(
      { input: headings[index]!.data, left: x(index), top: headingY },
      {
        input: raster,
        raw: { width, height, channels: 3 },
        left: x(index),
        top: imageY,
      },
    );
  }
  overlays.push(
    { input: low.data, left: margin, top: footerY },
    {
      input: legend,
      raw: { width: 256, height: 12, channels: 3 },
      left: margin + low.info.width + gap,
      top: footerY + 2,
    },
    {
      input: high.data,
      left: margin + low.info.width + 256 + 2 * gap,
      top: footerY,
    },
  );
  return sharp({
    create: {
      width: total,
      height:
        footerY + Math.max(14, low.info.height, high.info.height) + margin,
      channels: 3,
      background: "#f6f6f6",
    },
  })
    .composite(overlays)
    .png()
    .toBuffer();
}
