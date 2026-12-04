import { readFileSync } from "node:fs";

import {
  canvas,
  fontDirectory,
  fontFamily,
  image,
  imageAlt,
  labels,
  positions,
  seriesNames,
  tableRows,
  theme,
  type ProjectPage,
} from "./project.ts";

type Options = Record<string, unknown>;
export type AuthorNode = { append(...children: AuthorNode[]): AuthorNode };

// The benchmark installs the caller's artifact as a production dependency inside Docker.
const vanillaEntry = "@officedk/pptxdk/vanilla";
type AuthorApi = {
  font(name: string, faces: { data: Uint8Array }[]): unknown;
  defineTheme(options: Options): unknown;
  defineSlideLayout(options: Options): unknown;
  deck(options: Options): AuthorNode;
  slideMaster(options: Options): AuthorNode;
  slideLayout(layout: unknown): AuthorNode;
  slide(options: Options): AuthorNode;
  text(content: string | readonly unknown[], options: Options): AuthorNode;
  span(content: string, options: Options): unknown;
  chart(options: Options): AuthorNode;
  table(options: Options): AuthorNode;
  row(options: Options): AuthorNode;
  cell(text: string): AuthorNode;
  image(options: Options): AuthorNode;
};

function box([left, top, width, height]: readonly number[]) {
  return { position: "absolute", left, top, width, height };
}

export async function makeSdkDeck(pages: ProjectPage[]): Promise<AuthorNode> {
  const sdk = (await import(vanillaEntry)) as AuthorApi;
  const font = sdk.font(
    fontFamily,
    ["400", "700"].map((weight) => ({
      data: readFileSync(new URL(`Jost-${weight}.ttf`, fontDirectory)),
    })),
  );
  const brand = sdk.defineTheme({
    name: theme.name,
    colors: Object.fromEntries(
      Object.entries(theme.colors).map(([key, hex]) => [key, `#${hex}`]),
    ),
    fonts: { major: font, minor: font },
  });
  const layout = sdk.defineSlideLayout({
    id: "relay",
    name: "Relay slide",
    placeholders: {
      heading: {
        type: "title",
        style: {
          ...box(positions(pages[0]!).title),
          fontFamily: font,
          fontSize: 47,
          fontWeight: 700,
          color: "dk1",
        },
      },
    },
  });
  const deck = sdk.deck({
    ...canvas,
    title: theme.name,
    theme: brand,
    style: { fontFamily: font },
  });
  deck.append(
    sdk.slideMaster({ id: "relay-master" }).append(sdk.slideLayout(layout)),
  );
  for (const page of pages) {
    const position = positions(page);
    const slide = sdk.slide({
      id: `relay-${page.number}`,
      layout,
      placeholders: { heading: page.title },
      style: { background: "lt1" },
    });
    slide.append(
      sdk.text(
        [
          sdk.span(page.lead, { style: { fontWeight: 700, color: "accent1" } }),
          page.detail,
        ],
        { style: { ...box(position.overview), fontSize: 21, color: "dk2" } },
      ),
      sdk.chart({
        style: box(position.figure),
        groups: [
          {
            kind: "column",
            data: { kind: "shared-categories", categories: labels },
            series: [
              { name: seriesNames[0], values: page.observed, color: "accent1" },
              { name: seriesNames[1], values: page.targets, color: "accent2" },
            ],
          },
        ],
        legend: { position: "bottom" },
      }),
      sdk
        .table({
          columns: [182, 163, "1fr"],
          style: {
            ...box(position.table),
            fontSize: 17,
            background: "lt2",
            color: "dk1",
          },
        })
        .append(
          ...tableRows(page).map((cells) =>
            sdk
              .row({ style: { height: 42 } })
              .append(...cells.map((text) => sdk.cell(text))),
          ),
        ),
    );
    if (page.withImage) {
      slide.append(
        sdk.image({
          src: readFileSync(image),
          alt: imageAlt,
          style: box(position.image),
        }),
      );
    }
    deck.append(slide);
  }
  return deck;
}
