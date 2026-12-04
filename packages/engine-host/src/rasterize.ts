import { EngineHostError } from "./error.ts";
import type { ExportedSlide, SlideExportOptions } from "./index.ts";

export const pdfRasterizerDescription = "MuPDF.js 1.28.6 to sRGB PNG";

export function validateSlideExportOptions({
  width,
  height,
  pages,
}: SlideExportOptions): void {
  if (
    ![width, height].every(
      (value) => Number.isSafeInteger(value) && value > 0,
    ) ||
    (pages &&
      (!pages.length ||
        new Set(pages).size !== pages.length ||
        !pages.every((page) => Number.isSafeInteger(page) && page > 0)))
  ) {
    throw new EngineHostError(
      "invalid-export",
      "Specify positive integer dimensions and distinct one-based pages.",
    );
  }
}

/** Rasterize selected one-based pages of a vector PDF onto exact-size sRGB PNG canvases. */
export async function rasterizePdf(
  pdf: Uint8Array,
  { width, height, pages }: SlideExportOptions,
  expectedPageCount?: number,
): Promise<ExportedSlide[]> {
  const { ColorSpace, Document, DrawDevice, Matrix, Pixmap } =
    await import("mupdf");
  const document = Document.openDocument(pdf, "application/pdf");
  try {
    const pageCount = document.countPages();
    if (
      pageCount === 0 ||
      (expectedPageCount !== undefined && expectedPageCount !== pageCount)
    ) {
      throw new Error(
        "The PDF page count does not match the exported document.",
      );
    }
    return (
      pages ?? Array.from({ length: pageCount }, (_, index) => index + 1)
    ).map((page) => {
      const source = document.loadPage(page - 1);
      try {
        const [left, top, right, bottom] = source.getBounds();
        const scaleX = width / (right - left);
        const scaleY = height / (bottom - top);
        // Fix the canvas bounds explicitly to avoid floating-point rounding in Page.toPixmap.
        const pixmap = new Pixmap(
          ColorSpace.DeviceRGB,
          [0, 0, width, height],
          false,
        );
        try {
          pixmap.clear(255);
          const draw = new DrawDevice(Matrix.identity, pixmap);
          try {
            source.run(draw, [
              scaleX,
              0,
              0,
              scaleY,
              -left * scaleX,
              -top * scaleY,
            ]);
            draw.close();
          } finally {
            draw.destroy();
          }
          return { page, png: pixmap.asPNG() };
        } finally {
          pixmap.destroy();
        }
      } finally {
        source.destroy();
      }
    });
  } finally {
    document.destroy();
  }
}
