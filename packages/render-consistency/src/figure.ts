import { drawComparison as drawFrameComparison } from "@pptxbench/core";

type SlideFigure = Omit<Parameters<typeof drawFrameComparison>[0], "title"> & {
  sample: string;
  page: number;
};

export async function drawComparison({
  sample,
  page,
  ...figure
}: SlideFigure): Promise<Buffer> {
  return drawFrameComparison({ title: `${sample}, slide ${page}`, ...figure });
}
