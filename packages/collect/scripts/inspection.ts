import { posix } from "node:path";

import { labels, seriesNames, tableRows, type ProjectPage } from "./project.ts";

type NativeSeries = {
  name: string;
  categories: readonly string[];
  values: readonly (number | null)[];
};
export type SlideSummary = {
  text: string;
  tables: readonly (readonly (readonly string[])[])[];
  series: readonly NativeSeries[];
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
      .replaceAll(/^!\[[^\]\n]*\]\([^\n]*\)$/gmu, "");
    return { text, tables, series };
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
    }>;
  };
  const { document } = await importPptx(archive);
  return children(document)
    .filter(({ kind }) => kind === "slide")
    .map((slide) => {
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
const drawing = "http://schemas.openxmlformats.org/drawingml/2006/main";
const documentRelationships =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const packageRelationships =
  "http://schemas.openxmlformats.org/package/2006/relationships";

type Relationship = { target: string; external: boolean };

function first(node: XmlNode, namespace: string, name: string) {
  return node.getElementsByTagNameNS(namespace, name)[0];
}

/** Verify that every page carries the expected picture as the neutral OOXML
 * picture structure: one `<p:pic>`, a relationship to a non-empty media part,
 * and a positive extent. Picture alternative text is optional and ignored. */
export async function verifyImages(
  archive: Uint8Array,
  pages: readonly Pick<ProjectPage, "number" | "withImage">[],
): Promise<void> {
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
  const entries = unzipSync(archive, {
    filter: ({ name }) =>
      name === "ppt/presentation.xml" ||
      name === "ppt/_rels/presentation.xml.rels" ||
      /^ppt\/slides\/[^/]+\.xml$/u.test(name) ||
      /^ppt\/slides\/_rels\/[^/]+\.rels$/u.test(name) ||
      /^ppt\/media\/[^/]+$/u.test(name),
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
  function relationships(part: string): Map<string, Relationship> {
    const result = new Map<string, Relationship>();
    if (!entries[part]) return result;
    for (const item of Array.from(
      parse(part).getElementsByTagNameNS(packageRelationships, "Relationship"),
    )) {
      const id = item.getAttribute("Id");
      const target = item.getAttribute("Target");
      if (id && target)
        result.set(id, {
          target,
          external: item.getAttribute("TargetMode") === "External",
        });
    }
    return result;
  }

  const slideIds = Array.from(
    parse("ppt/presentation.xml").getElementsByTagNameNS(presentation, "sldId"),
  );
  if (slideIds.length !== pages.length)
    throw new Error(
      `Expected ${pages.length} slides, found ${slideIds.length}`,
    );
  const slideTargets = relationships("ppt/_rels/presentation.xml.rels");
  for (const [index, page] of pages.entries()) {
    const id = slideIds[index]!.getAttributeNS(documentRelationships, "id");
    const target = id ? slideTargets.get(id)?.target : undefined;
    if (!target)
      throw new Error(`Missing slide relationship for slide ${page.number}`);
    const slidePart = posix.resolve("/ppt", target).slice(1);
    const slide = parse(slidePart);
    const pictures = Array.from(
      slide.getElementsByTagNameNS(presentation, "pic"),
    );
    const expected = page.withImage ? 1 : 0;
    if (pictures.length !== expected)
      throw new Error(
        `Slide ${page.number} has ${pictures.length} picture(s), expected ${expected}`,
      );
    if (pictures.length === 0) continue;
    const slideRelationships = relationships(
      posix.join(
        posix.dirname(slidePart),
        "_rels",
        `${posix.basename(slidePart)}.rels`,
      ),
    );
    for (const picture of pictures) {
      const blip = first(picture, drawing, "blip");
      const embed = blip?.getAttributeNS(documentRelationships, "embed");
      if (!embed)
        throw new Error(
          `Slide ${page.number} picture has no media relationship`,
        );
      const mediaTarget = slideRelationships.get(embed);
      if (!mediaTarget)
        throw new Error(
          `Slide ${page.number} picture relationship ${embed} is missing`,
        );
      if (mediaTarget.external)
        throw new Error(
          `Slide ${page.number} picture relationship ${embed} is external`,
        );
      const mediaPart = posix
        .resolve("/", posix.dirname(slidePart), mediaTarget.target)
        .slice(1);
      if (!mediaPart.startsWith("ppt/media/"))
        throw new Error(
          `Slide ${page.number} picture relationship ${embed} does not reference media`,
        );
      const media = entries[mediaPart];
      if (!media || media.length === 0)
        throw new Error(
          `Slide ${page.number} picture is missing media part ${mediaPart}`,
        );
      const spPr = first(picture, presentation, "spPr");
      const xfrm = spPr && first(spPr, drawing, "xfrm");
      const extent = xfrm && first(xfrm, drawing, "ext");
      const cx = Number(extent?.getAttribute("cx"));
      const cy = Number(extent?.getAttribute("cy"));
      if (!(Number.isFinite(cx) && Number.isFinite(cy) && cx > 0 && cy > 0))
        throw new Error(
          `Slide ${page.number} picture extent is not positive (${cx} × ${cy})`,
        );
    }
  }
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
    const { series, tables, text } = summaries[index]!;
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
  }
}
