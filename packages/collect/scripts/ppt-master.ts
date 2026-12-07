import { copyFile, mkdir, writeFile } from "node:fs/promises";
import { join } from "node:path";
import { fileURLToPath } from "node:url";

import {
  canvas,
  fontFamily,
  image,
  labels,
  positions,
  seriesNames,
  tableRows,
  theme,
  type ProjectPage,
} from "./project.ts";

const relayImage = fileURLToPath(image);

function escapeXml(value: string): string {
  return value
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;");
}

function pageSvg(page: ProjectPage): string {
  const position = positions(page);
  const [titleX, titleY, titleWidth] = position.title;
  const [overviewX, overviewY] = position.overview;
  const [figureX, figureY, figureWidth, figureHeight] = position.figure;
  const [tableX, tableY, tableWidth, tableHeight] = position.table;
  const headingHeight = overviewY + 58 - titleY;
  const rows = tableRows(page);
  const [columns, ...body] = rows;
  const chart = {
    x: figureX,
    y: figureY,
    width: figureWidth,
    height: figureHeight,
    name: `p${page.number}-chart`,
    type: "column",
    categories: labels,
    series: [
      { name: seriesNames[0], values: page.observed },
      { name: seriesNames[1], values: page.targets },
    ],
    style: {
      colors: [theme.colors.accent1, theme.colors.accent2],
      font_family: fontFamily,
      font_size: 12,
    },
  };
  const table = {
    x: tableX,
    y: tableY,
    width: tableWidth,
    height: tableHeight,
    name: `p${page.number}-table`,
    schema: "ppt-master.semantic-table.v2",
    columns,
    rows: body,
    column_widths: [1.9, 1.7, 1.77],
    row_heights: Array.from({ length: body.length + 1 }, () => 0.43),
    style: {
      font_family: fontFamily,
      font_size: 13,
      header_fill: `#${theme.colors.accent1}`,
      header_text: `#${theme.colors.lt1}`,
      body_text: `#${theme.colors.dk1}`,
      band_fill: `#${theme.colors.lt2}`,
      border_color: `#${theme.colors.accent1}`,
      border_width: 0.5,
    },
  };
  const picture = page.withImage
    ? `
  <g id="p${page.number}-image" data-pptx-bounds="${position.image[0]} ${position.image[1]} ${position.image[2]} ${position.image[3]}">
    <image id="p${page.number}-picture" x="${position.image[0]}" y="${position.image[1]}" width="${position.image[2]}" height="${position.image[3]}" href="../images/relay.png" preserveAspectRatio="xMidYMid meet"/>
  </g>`
    : "";
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${canvas.width}" height="${canvas.height}" viewBox="0 0 ${canvas.width} ${canvas.height}" lang="en-US" font-family="${fontFamily}" data-pptx-page-role="content">
  <rect id="p${page.number}-background" x="0" y="0" width="${canvas.width}" height="${canvas.height}" fill="#${theme.colors.lt1}" data-pptx-role="background"/>
  <g id="p${page.number}-heading" data-pptx-bounds="${titleX} ${titleY} ${titleWidth} ${headingHeight}">
    <text id="p${page.number}-title" x="${titleX}" y="${titleY + 48}" font-size="35" font-weight="700" fill="#${theme.colors.dk1}">${escapeXml(page.title)}</text>
    <text id="p${page.number}-lead" x="${overviewX}" y="${overviewY + 22}" font-size="16" font-weight="700" fill="#${theme.colors.accent1}">${escapeXml(page.lead)}</text>
    <text id="p${page.number}-detail" x="${overviewX}" y="${overviewY + 43}" font-size="16" fill="#${theme.colors.dk2}">${escapeXml(page.detail)}</text>
  </g>
  <g id="p${page.number}-chart" data-pptx-replace-with="chart" data-pptx-native-authority="json" data-pptx-bounds="${figureX} ${figureY} ${figureWidth} ${figureHeight}">
    <metadata type="application/json">${escapeXml(JSON.stringify(chart))}</metadata>
    <rect x="${figureX}" y="${figureY}" width="${figureWidth}" height="${figureHeight}" fill="#${theme.colors.lt2}"/>
  </g>
  <g id="p${page.number}-table" data-pptx-replace-with="table" data-pptx-native-authority="json" data-pptx-bounds="${tableX} ${tableY} ${tableWidth} ${tableHeight}">
    <metadata type="application/json">${escapeXml(JSON.stringify(table))}</metadata>
    <rect x="${tableX}" y="${tableY}" width="${tableWidth}" height="${tableHeight}" fill="#${theme.colors.lt2}"/>
  </g>${picture}
</svg>
`;
}

/** Write the shared authoring project as flat canvas pages with native table
 * and chart JSON payloads. SVG names sort in slide order. */
export async function writePptMasterProject(
  output: string,
  pages: readonly ProjectPage[],
): Promise<string> {
  const project = join(output, "ppt-master");
  const svgDirectory = join(project, "svg_output");
  await mkdir(svgDirectory, { recursive: true });
  if (pages.some((page) => page.withImage)) {
    const imageDirectory = join(project, "images");
    await mkdir(imageDirectory, { recursive: true });
    await copyFile(relayImage, join(imageDirectory, "relay.png"));
  }
  for (const page of pages) {
    await writeFile(
      join(svgDirectory, `slide_${String(page.number).padStart(2, "0")}.svg`),
      pageSvg(page),
    );
  }
  return project;
}
