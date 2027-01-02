import { createRequire } from "node:module";
import { resolve } from "node:path";
import { fileURLToPath } from "node:url";

import {
  canvas,
  fontFamily,
  image,
  imageAlt,
  labels,
  positions,
  seriesNames,
  tableRows,
  theme,
  unitsPerInch,
  type ProjectPage,
} from "./project.ts";

const require = createRequire(import.meta.url);
type Options = Record<string, unknown>;
type Presentation = {
  layout: string;
  title: string;
  theme: Options;
  defineLayout(options: Options): void;
  defineSlideMaster(options: Options): void;
  addSlide(options: Options): {
    addText(text: string | Options[], options: Options): void;
    addTable(rows: string[][], options: Options): void;
    addChart(type: string, data: Options[], options: Options): void;
    addImage(options: Options): void;
  };
  writeFile(options: Options): Promise<unknown>;
};

function box([left, top, width, height]: readonly number[]) {
  return {
    x: left! / unitsPerInch,
    y: top! / unitsPerInch,
    w: width! / unitsPerInch,
    h: height! / unitsPerInch,
  };
}

/** Render the shared authoring project with the upstream skill's structured deck and theme patch. */
export async function generateAnthropic(
  pptx: string,
  pages: ProjectPage[],
): Promise<void> {
  const PptxGenJS = require("pptxgenjs") as new () => Presentation;
  // The collector container sets WORKDIR to /opt/pptxbench where vendor/pptx/ is staged.
  const { applyTheme } = require(
    resolve(process.cwd(), "vendor/pptx/scripts/apply_theme.js"),
  ) as {
    applyTheme: (
      pptx: string,
      theme: typeof import("./project.ts").theme,
    ) => Promise<void>;
  };
  const deck = new PptxGenJS();
  deck.defineLayout({
    name: "Relay canvas",
    width: canvas.width / unitsPerInch,
    height: canvas.height / unitsPerInch,
  });
  deck.layout = "Relay canvas";
  deck.title = theme.name;
  deck.theme = {
    headFontFace: fontFamily,
    bodyFontFace: fontFamily,
    lang: "en-US",
  };
  const titleBox = box(positions(pages[0]!).title);
  deck.defineSlideMaster({
    title: "Relay slide",
    background: { color: "bg1" },
    objects: [
      {
        placeholder: {
          options: {
            ...titleBox,
            name: "heading",
            type: "title",
            color: "tx1",
            fontSize: 35,
            bold: true,
            margin: 0,
          },
          text: "",
        },
      },
    ],
  });
  for (const page of pages) {
    const position = positions(page);
    const slide = deck.addSlide({ masterName: "Relay slide" });
    slide.addText(page.title, { placeholder: "heading", margin: 0 });
    slide.addText(
      [
        { text: page.lead, options: { bold: true, color: "accent1" } },
        { text: page.detail },
      ],
      { ...box(position.overview), fontSize: 16, margin: 0, color: "tx2" },
    );
    slide.addChart(
      "bar",
      [
        {
          name: seriesNames[0],
          labels: [...labels],
          values: [...page.observed],
        },
        {
          name: seriesNames[1],
          labels: [...labels],
          values: [...page.targets],
        },
      ],
      {
        ...box(position.figure),
        barDir: "col",
        barGrouping: "clustered",
        chartColors: ["accent1", "accent2"],
        catAxisLabelFontFace: "+mn-lt",
        valAxisLabelFontFace: "+mn-lt",
        legendFontFace: "+mn-lt",
        showLegend: true,
        legendPos: "b",
        valAxisMaxVal: 100,
      },
    );
    slide.addTable(tableRows(page), {
      ...box(position.table),
      fontSize: 13,
      fontFace: fontFamily,
      color: theme.colors.dk1,
      fill: { color: theme.colors.lt2 },
      border: { color: theme.colors.accent1, pt: 0.5 },
      colW: [1.9, 1.7, 1.77],
      rowH: 0.43,
    });
    if (page.withImage) {
      slide.addImage({
        ...box(position.image),
        path: fileURLToPath(image),
        altText: imageAlt,
      });
    }
  }

  await deck.writeFile({ fileName: pptx });
  await applyTheme(pptx, theme);
}
