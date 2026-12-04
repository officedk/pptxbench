import { posix } from "node:path";

import {
  imageAlt,
  labels,
  seriesNames,
  tableRows,
  type ProjectPage,
} from "./project.ts";

type NativeSeries = {
  name: string;
  categories: readonly string[];
  values: readonly (number | null)[];
};
export type SlideSummary = {
  text: string;
  tables: readonly (readonly (readonly string[])[])[];
  series: readonly NativeSeries[];
  imageDescriptions: readonly string[];
};

function markdownRows(table: string): string[][] {
  return table
    .trim()
    .split("\n")
    .map((line) =>
      line
        .split(/(?<!\\)\|/u)
        .slice(1, -1)
        .map((cell) => cell.trim().replaceAll("\\|", "|")),
    );
}

export function skillSummary(markdown: string): SlideSummary[] {
  if (/\bnot readable \(/u.test(markdown)) throw new Error(markdown);
  const blocks = markdown.split(/<!-- Slide number: \d+ -->/u).slice(1);
  return blocks.map((block) => {
    const tables: string[][][] = [];
    const series: NativeSeries[] = [];
    const imageDescriptions: string[] = [];
    const text = block
      .split(/^### Notes:/mu, 1)[0]!
      .replaceAll(
        /^### Chart[^\n]*\n\n((?:^\|[^\n]+\n?)+)/gmu,
        (_, chart: string) => {
          const [head, , ...rows] = markdownRows(chart);
          for (const [index, name] of head!.slice(1).entries()) {
            series.push({
              name,
              categories: rows.map((cells) => cells[0]!),
              values: rows.map((cells) => Number(cells[index + 1])),
            });
          }
          return "\n";
        },
      )
      .replaceAll(/(?:^\|[^\n]+\n?)+/gmu, (table) => {
        const [head, , ...rows] = markdownRows(table);
        tables.push([head!, ...rows]);
        return "\n";
      })
      .replaceAll(/^!\[([^\]\n]*)\]\([^\n]*\)$/gmu, (_, alt: string) => {
        imageDescriptions.push(alt);
        return "";
      });
    return { text, tables, series, imageDescriptions };
  });
}

type ImportedNode = {
  kind: string;
  children: readonly (ImportedNode | { text: string })[];
  props: Readonly<Record<string, unknown>>;
};

function children(node: ImportedNode): ImportedNode[] {
  return node.children.filter((child) => "kind" in child);
}

function slideObjects(node: ImportedNode): ImportedNode[] {
  return children(node).flatMap((child) =>
    child.kind === "group" ? slideObjects(child) : [child],
  );
}

function plainText(node: ImportedNode): string {
  return node.children
    .map((child) => {
      if ("text" in child) return child.text;
      const text = plainText(child);
      return child.kind === "paragraph" ? `${text}\n` : text;
    })
    .join("");
}

type ImportedChartGroup = {
  data?: { kind: string; categories?: readonly string[] };
  series: readonly NativeSeries[];
};

export async function sdkSummary(archive: Uint8Array): Promise<SlideSummary[]> {
  const sdkEntry = "@officedk/pptxdk";
  const { importPptx } = (await import(sdkEntry)) as {
    importPptx: (bytes: Uint8Array) => Promise<{
      document: ImportedNode;
      report: {
        diagnostics: readonly {
          code: string;
          disposition: string;
          localName?: string;
          location: { part: string; xpath?: string };
        }[];
      };
    }>;
  };
  const { document, report } = await importPptx(archive);
  // The public importer can omit grouped tables and charts from the document.
  const omittedFrame = report.diagnostics.find(
    ({ code, disposition, localName, location }) =>
      code === "unsupported-mechanism" &&
      disposition === "omitted" &&
      localName === "graphicFrame" &&
      /\/p:grpSp(?:\/|\[)/u.test(location.xpath ?? ""),
  );
  if (omittedFrame) {
    const { part, xpath } = omittedFrame.location;
    throw new Error(`Unable to inspect a graphic frame in ${part} at ${xpath}`);
  }
  const descriptions = await readImageDescriptions(archive);
  return children(document)
    .filter(({ kind }) => kind === "slide")
    .map((slide, index) => {
      const objects = slideObjects(slide);
      return {
        text: objects
          .filter(({ kind }) => kind === "text")
          .map(plainText)
          .join("\n"),
        tables: objects
          .filter(({ kind }) => kind === "table")
          .map((table) =>
            children(table).map((row) => children(row).map(plainText)),
          ),
        series: objects
          .filter(({ kind }) => kind === "chart")
          .flatMap(({ props }) =>
            (props["groups"] as readonly ImportedChartGroup[]).flatMap(
              ({ data, series }) =>
                series.map(({ name, categories, values }) => ({
                  name,
                  categories:
                    data?.kind === "shared-categories"
                      ? data.categories!
                      : categories,
                  values,
                })),
            ),
          ),
        imageDescriptions: descriptions[index]!,
      };
    });
}

type XmlNode = {
  getAttribute(name: string): string | null;
  getAttributeNS(namespace: string, name: string): string | null;
  getElementsByTagNameNS(namespace: string, name: string): ArrayLike<XmlNode>;
};

const presentation =
  "http://schemas.openxmlformats.org/presentationml/2006/main";
const documentRelationships =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const packageRelationships =
  "http://schemas.openxmlformats.org/package/2006/relationships";

async function readImageDescriptions(archive: Uint8Array): Promise<string[][]> {
  // Use the description on each picture in the written archive, in slide order.
  const zipEntry = "fflate";
  const xmlEntry = "@xmldom/xmldom";
  const [{ unzipSync }, { DOMParser }] = await Promise.all([
    import(zipEntry) as Promise<{
      unzipSync: (
        bytes: Uint8Array,
        options: { filter: (file: { name: string }) => boolean },
      ) => Record<string, Uint8Array>;
    }>,
    import(xmlEntry) as Promise<{
      DOMParser: new () => {
        parseFromString(text: string, mimeType: "application/xml"): XmlNode;
      };
    }>,
  ]);
  const main = "ppt/presentation.xml";
  const relationships = "ppt/_rels/presentation.xml.rels";
  const entries = unzipSync(archive, {
    filter: ({ name }) =>
      name === main ||
      name === relationships ||
      /^ppt\/slides\/[^/]+\.xml$/u.test(name),
  });
  const parser = new DOMParser();
  function parse(part: string): XmlNode {
    const entry = entries[part];
    if (!entry) throw new Error(`Missing PPTX part ${part}`);
    return parser.parseFromString(
      Buffer.from(entry).toString("utf8"),
      "application/xml",
    );
  }
  const ids = Array.from(
    parse(main).getElementsByTagNameNS(presentation, "sldId"),
  );
  const targets = new Map(
    Array.from(
      parse(relationships).getElementsByTagNameNS(
        packageRelationships,
        "Relationship",
      ),
      (item) => [item.getAttribute("Id"), item.getAttribute("Target")],
    ),
  );
  return ids.map((slideId, index) => {
    const id = slideId.getAttributeNS(documentRelationships, "id");
    const target = id && targets.get(id);
    if (!target)
      throw new Error(`Missing slide relationship for page ${index + 1}`);
    const slide = parse(posix.resolve("/ppt", target).slice(1));
    return Array.from(
      slide.getElementsByTagNameNS(presentation, "pic"),
      (picture) =>
        picture
          .getElementsByTagNameNS(presentation, "cNvPr")[0]
          ?.getAttribute("descr") ?? "",
    );
  });
}

export function verifySummary(
  project: readonly ProjectPage[],
  summaries: SlideSummary[],
): void {
  if (summaries.length !== project.length)
    throw new Error(
      `Expected ${project.length} text summaries, found ${summaries.length}`,
    );
  for (const [index, page] of project.entries()) {
    const { imageDescriptions, series, tables, text } = summaries[index]!;
    const summary = text.replace(/\s+/gu, " ");
    for (const expected of [page.title, page.lead.trim(), page.detail]) {
      if (!summary.includes(expected))
        throw new Error(
          `Slide ${page.number} text is missing ${JSON.stringify(expected)} from ${JSON.stringify(summary)}`,
        );
    }
    if (JSON.stringify(tables) !== JSON.stringify([tableRows(page)]))
      throw new Error(
        `Unexpected native table on slide ${page.number}: ${JSON.stringify(tables)}`,
      );
    const expected = [page.observed, page.targets].map((values, series) => ({
      name: seriesNames[series],
      categories: labels,
      values,
    }));
    const observed = series.map(({ name, categories, values }) => ({
      name,
      categories,
      values,
    }));
    if (JSON.stringify(expected) !== JSON.stringify(observed))
      throw new Error(
        `Unexpected native chart data on slide ${page.number}: ${JSON.stringify(observed)}`,
      );
    if (
      JSON.stringify(imageDescriptions) !==
      JSON.stringify(page.withImage ? [imageAlt] : [])
    )
      throw new Error(
        `Unexpected image descriptions on slide ${page.number}: ${JSON.stringify(imageDescriptions)}`,
      );
  }
}
