import type { Entry, ZipFile } from "yauzl";

import { createFontProbe, type FontSelection } from "./fonts.ts";
import { measureShapeGeometry, pageCoordinates } from "./geometry.ts";
import {
  contentTypesPart,
  hasRelationshipType,
  isRelationshipPart,
  partKey,
  readContentTypes,
  readRelationships,
  relationshipContentType,
  rootRels,
  type MissingTarget,
  type Relation,
} from "./opc.ts";
import {
  child,
  createPlaceholderResolver,
  shapeTree,
  slideShapeTree,
} from "./shapes.ts";
import {
  emptyOoxmlStructure,
  measureSlide,
  type OoxmlStructure,
} from "./structure.ts";
import { attribute, descendants, is, ns, parseXml, type Xml } from "./xml.ts";
import { openZip, readZipEntry } from "./zip.ts";

const typesPartKey = partKey(contentTypesPart);
const slidePrefix =
  "application/vnd.openxmlformats-officedocument.presentationml.";
const chartContentType =
  "application/vnd.openxmlformats-officedocument.drawingml.chart+xml";

type SlideDetails = {
  fonts: FontSelection[];
  shapes: ReturnType<typeof measureShapeGeometry>["geometry"][];
};

export type OoxmlProbe = {
  integrity: {
    zip: boolean;
    contentTypes: boolean;
    relationships: boolean;
    complete: boolean;
    missingTargets: MissingTarget[];
    invalidParts: string[];
    zipError?: string;
  };
  structure: OoxmlStructure | null;
  paragraphs: string[] | null;
  slideDetails: (SlideDetails | null)[] | null;
};

/** Inspect a PPTX in memory. Damaged archives yield integrity diagnostics;
 * unavailable structure is represented by null. Paragraphs come from slide
 * content, with whitespace collapsed across runs and explicit line breaks. */
export async function probeOoxml(bytes: Uint8Array): Promise<OoxmlProbe> {
  const integrity: OoxmlProbe["integrity"] = {
    zip: false,
    contentTypes: false,
    relationships: false,
    complete: false,
    missingTargets: [],
    invalidParts: [],
  };
  const entries = new Map<string, Entry>();
  const metadata = new Map<string, Buffer>();
  let zip: ZipFile;
  try {
    const opened = await openZip(bytes);
    zip = opened.zip;
    for (const entry of opened.entries) {
      if (entry.fileName.endsWith("/")) {
        await readZipEntry(zip, entry, false);
        continue;
      }
      const key = partKey(entry.fileName);
      if (entries.has(key))
        throw new Error(`Duplicate ZIP member ${entry.fileName}`);
      entries.set(key, entry);
    }
    for (const [key, entry] of entries) {
      const retain = key === typesPartKey || isRelationshipPart(key);
      const data = await readZipEntry(zip, entry, retain);
      if (retain) metadata.set(key, data);
    }
    integrity.zip = true;
  } catch (error) {
    integrity.zipError = error instanceof Error ? error.message : String(error);
    return { integrity, structure: null, paragraphs: null, slideDetails: null };
  }

  const invalidParts = new Set<string>();
  const name = (key: string) => entries.get(key)?.fileName ?? key;
  let types: ReturnType<typeof readContentTypes> | undefined;
  try {
    const declaration = metadata.get(typesPartKey);
    if (!declaration) throw new Error("Missing content types");
    const parsed = readContentTypes(declaration);
    types = parsed;
    integrity.contentTypes =
      Array.from(entries.keys()).every((key) => {
        if (key === typesPartKey) return true;
        const type = parsed.lookup(key)?.toLowerCase();
        return (
          type !== undefined &&
          (type === relationshipContentType) === isRelationshipPart(key)
        );
      }) &&
      Array.from(parsed.overrides.keys()).every((key) => entries.has(key));
    if (!integrity.contentTypes) invalidParts.add(contentTypesPart);
  } catch {
    invalidParts.add(contentTypesPart);
  }

  const relations = new Map<string, Map<string, Relation>>();
  for (const key of Array.from(metadata.keys())
    .filter(isRelationshipPart)
    .sort()) {
    try {
      const list = readRelationships(key, metadata.get(key)!);
      relations.set(list.source, list.relations);
      if (list.source && !entries.has(list.source)) invalidParts.add(name(key));
      for (const { id, target, part } of list.relations.values()) {
        if (part === undefined || entries.has(part)) continue;
        integrity.missingTargets.push({
          relationshipPart: name(key),
          id,
          target,
          ...(part ? { resolvedPart: part } : {}),
        });
      }
    } catch {
      invalidParts.add(name(key));
    }
  }
  const presentation = Array.from(relations.get("")?.values() ?? []).filter(
    (rel) => hasRelationshipType(rel, "officeDocument"),
  );
  if (presentation.length !== 1 || !presentation[0]?.part)
    invalidParts.add(rootRels);
  integrity.relationships =
    integrity.missingTargets.length === 0 &&
    !Array.from(invalidParts).some((key) =>
      isRelationshipPart(key.toLowerCase()),
    );
  const presentationPart = presentation[0]?.part;

  const parsedXml = new Map<string, Promise<Xml>>();

  async function xmlPart(
    key: string,
    uri: string,
    local: string,
  ): Promise<Xml | null> {
    try {
      const entry = entries.get(key);
      if (!entry) throw new Error("Missing XML part");
      let parsed = parsedXml.get(key);
      if (!parsed) {
        parsed = readZipEntry(zip, entry, true).then(parseXml);
        parsedXml.set(key, parsed);
      }
      const root = await parsed;
      if (!is(root, uri, local)) throw new Error("Unexpected XML root");
      return root;
    } catch {
      invalidParts.add(name(key));
      return null;
    }
  }
  const root =
    presentationPart && (await xmlPart(presentationPart, ns.p, "presentation"));
  if (!root || !types) {
    integrity.invalidParts = Array.from(invalidParts).sort();
    return { integrity, structure: null, paragraphs: null, slideDetails: null };
  }

  async function relatedXml(
    part: string | undefined,
    relationType: string,
    uri: string,
    local: string,
  ) {
    const key =
      part &&
      Array.from(relations.get(part)?.values() ?? []).find(
        (relation) =>
          relation.part && hasRelationshipType(relation, relationType),
      )?.part;
    return {
      key: key || undefined,
      xml: key && entries.has(key) ? await xmlPart(key, uri, local) : null,
    };
  }

  const counts = emptyOoxmlStructure();
  const slideDetails: (SlideDetails | null)[] = [];
  const paragraphs: string[] = [];
  const slideList = root.children.find((node) => is(node, ns.p, "sldIdLst"));
  for (const item of slideList?.children ?? []) {
    if (!is(item, ns.p, "sldId")) continue;
    counts.slides++;
    slideDetails.push(null);
    const id = attribute(item, "id", ns.rels);
    const relation =
      id === undefined ? undefined : relations.get(presentationPart)?.get(id);
    if (!relation?.part || !hasRelationshipType(relation, "slide")) {
      invalidParts.add(name(presentationPart));
      continue;
    }
    const slidePart = relation.part;
    const slide = await xmlPart(slidePart, ns.p, "sld");
    if (!slide) continue;
    measureSlide(slide, counts, paragraphs);
    const layout = await relatedXml(
      relation.part,
      "slideLayout",
      ns.p,
      "sldLayout",
    );
    const master = await relatedXml(
      layout.key,
      "slideMaster",
      ns.p,
      "sldMaster",
    );
    const slideOverride = (
      await relatedXml(slidePart, "themeOverride", ns.a, "themeOverride")
    ).xml;
    const layoutOverride = (
      await relatedXml(layout.key, "themeOverride", ns.a, "themeOverride")
    ).xml;
    const theme =
      [slideOverride, layoutOverride].find((part) =>
        child(part, ns.a, "fontScheme"),
      ) ??
      (await relatedXml(master.key, "theme", ns.a, "theme")).xml ??
      (await relatedXml(presentationPart, "theme", ns.a, "theme")).xml;
    const resolvePlaceholder = createPlaceholderResolver(
      layout.xml,
      master.xml,
    );
    const measureFont = createFontProbe(root, master.xml, theme);
    const page: SlideDetails = { fonts: [], shapes: [] };
    async function visit(tree: Xml | null, space: typeof pageCoordinates) {
      for (const shape of shapeTree(tree)) {
        const inherited = resolvePlaceholder(shape);
        const data = child(child(shape, ns.a, "graphic"), ns.a, "graphicData");
        const ref = child(data, ns.c, "chart");
        const chartId = ref && attribute(ref, "id", ns.rels);
        const chartRelation = chartId && relations.get(slidePart)?.get(chartId);
        const chart =
          chartRelation &&
          chartRelation.part &&
          entries.has(chartRelation.part) &&
          hasRelationshipType(chartRelation, "chart")
            ? await xmlPart(chartRelation.part, ns.c, "chartSpace")
            : null;
        measureFont(shape, inherited, page.fonts, chart);
        const { geometry, children } = measureShapeGeometry(
          shape,
          inherited,
          space,
        );
        page.shapes.push(geometry);
        if (shape.local === "grpSp") await visit(shape, children);
      }
    }
    await visit(slideShapeTree(slide), pageCoordinates);
    counts.fontSelections += page.fonts.length;
    counts.locatedShapes += page.shapes.filter(
      ({ box }) => box !== null,
    ).length;
    slideDetails[slideDetails.length - 1] = page;
  }
  for (const key of entries.keys()) {
    switch (types.lookup(key)) {
      case slidePrefix + "slideMaster+xml":
        if (await xmlPart(key, ns.p, "sldMaster")) counts.slideMasters++;
        break;
      case slidePrefix + "slideLayout+xml":
        if (await xmlPart(key, ns.p, "sldLayout")) counts.slideLayouts++;
        break;
      case chartContentType: {
        const chart = await xmlPart(key, ns.c, "chartSpace");
        if (!chart) break;
        counts.charts++;
        for (const child of descendants(chart)) {
          if (is(child, ns.c, "ser")) counts.chartSeries++;
        }
        break;
      }
    }
  }
  integrity.invalidParts = Array.from(invalidParts).sort();
  integrity.complete =
    integrity.contentTypes &&
    integrity.relationships &&
    !integrity.invalidParts.length;
  return { integrity, structure: counts, paragraphs, slideDetails };
}
