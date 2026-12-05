import { readFile, readdir } from "node:fs/promises";
import { join, relative, sep } from "node:path";

import { unzipSync } from "fflate";
import { SaxesParser } from "saxes";

import { EngineHostError } from "./error.ts";
import type { WindowsEngine } from "./index.ts";

/** The Windows desktop operations needed to resave one presentation. */
export interface ResaveHost {
  open(
    engine: WindowsEngine,
    options: { pptx: Uint8Array; visible?: boolean },
  ): Promise<{ sessionId: string }>;
  saveAs(engine: WindowsEngine, sessionId: string): Promise<Uint8Array>;
  close(engine: WindowsEngine, sessionId: string): Promise<void>;
}

export type XmlDifferenceKind = "element" | "attribute" | "text";
export type XmlDifferenceType = "added" | "removed" | "changed";

/**
 * One semantic XML change.
 *
 * `path` addresses the element that carries the change. Attribute and text
 * differences and added elements use the resaved tree, where the element
 * exists. A removed element no longer exists there, so its path addresses the
 * source tree instead; sibling indexes can differ between the two trees.
 */
export interface XmlDifference {
  type: XmlDifferenceType;
  kind: XmlDifferenceKind;
  /** Slash-separated element path using conventional OOXML namespace prefixes. */
  path: string;
  /** Qualified element name for element differences. */
  name?: string;
  /** Qualified attribute name for attribute differences. */
  attribute?: string;
  before?: string;
  after?: string;
}

export interface ResavedPartDiff {
  /** OPC part name, for example `ppt/slides/slide1.xml`. */
  part: string;
  status: "added" | "removed" | "changed";
  /** Set when a non-XML part changed without element-level detail. */
  binary?: boolean;
  differences?: readonly XmlDifference[];
}

export interface ArchiveDifferenceSummary {
  parts: number;
  addedParts: number;
  removedParts: number;
  changedParts: number;
}

export interface ArchiveDifferences {
  parts: readonly ResavedPartDiff[];
  summary: ArchiveDifferenceSummary;
}

export interface ResavedFileDiff {
  /** Path relative to the input directory, always using `/` separators. */
  file: string;
  /** Source size in bytes, or 0 when the file could not be read. */
  sourceBytes: number;
  resavedBytes: number | null;
  /** Only parts with a difference are listed; identical parts stay implicit. */
  parts: readonly ResavedPartDiff[];
  error?: { code: string; message: string };
}

export interface ResaveDiffSummary extends ArchiveDifferenceSummary {
  files: number;
  failures: number;
  /** Element, attribute, and text differences across every resaved part. */
  added: number;
  removed: number;
  changed: number;
}

export interface ResaveDiffReport {
  engine: WindowsEngine;
  input: string;
  files: readonly ResavedFileDiff[];
  summary: ResaveDiffSummary;
}

const relationshipNamespace =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const packageRelationshipNamespace =
  "http://schemas.openxmlformats.org/package/2006/relationships";
const contentTypesNamespace =
  "http://schemas.openxmlformats.org/package/2006/content-types";
const markupCompatibilityNamespace =
  "http://schemas.openxmlformats.org/markup-compatibility/2006";
const xmlNamespace = "http://www.w3.org/XML/1998/namespace";
const xsiNamespace = "http://www.w3.org/2001/XMLSchema-instance";

// Display prefixes are fixed by namespace URI, not by the source document's
// declarations, so a prefix rewrite never changes an element path.
const namespacePrefixes = new Map<string, string>([
  ["http://schemas.openxmlformats.org/presentationml/2006/main", "p"],
  ["http://schemas.openxmlformats.org/drawingml/2006/main", "a"],
  [relationshipNamespace, "r"],
  [packageRelationshipNamespace, ""],
  [contentTypesNamespace, ""],
  [
    "http://schemas.openxmlformats.org/package/2006/metadata/core-properties",
    "",
  ],
  [
    "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties",
    "",
  ],
  [
    "http://schemas.openxmlformats.org/officeDocument/2006/custom-properties",
    "",
  ],
  [
    "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes",
    "vt",
  ],
  ["http://schemas.openxmlformats.org/officeDocument/2006/bibliography", "b"],
  ["http://schemas.openxmlformats.org/officeDocument/2006/math", "m"],
  ["http://schemas.openxmlformats.org/drawingml/2006/chart", "c"],
  ["http://schemas.openxmlformats.org/drawingml/2006/chartDrawing", "cdr"],
  ["http://schemas.openxmlformats.org/drawingml/2006/diagram", "dgm"],
  ["http://schemas.openxmlformats.org/drawingml/2006/lockedCanvas", "lc"],
  ["http://schemas.openxmlformats.org/drawingml/2006/picture", "pic"],
  [
    "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing",
    "xdr",
  ],
  [
    "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
    "wp",
  ],
  [markupCompatibilityNamespace, "mc"],
  ["http://schemas.microsoft.com/office/powerpoint/2010/main", "p14"],
  ["http://schemas.microsoft.com/office/drawing/2010/main", "a14"],
  ["http://schemas.microsoft.com/office/powerpoint/2012/main", "p15"],
  ["http://schemas.microsoft.com/office/drawing/2012/main", "a15"],
  ["http://schemas.microsoft.com/office/powerpoint/2015/09/main", "p16"],
  ["http://schemas.microsoft.com/office/drawing/2015/09/main", "a16"],
  ["http://schemas.microsoft.com/office/powerpoint/2016/11/main", "p17"],
  ["http://schemas.microsoft.com/office/drawing/2016/11/main", "a17"],
  ["http://schemas.microsoft.com/office/word/2010/wordprocessingGroup", "wpg"],
  ["http://schemas.microsoft.com/office/word/2010/wordprocessingShape", "wps"],
  [xmlNamespace, "xml"],
  [xsiNamespace, "xsi"],
]);

interface XmlAttribute {
  key: string;
  name: string;
  value: string;
}

interface XmlElement {
  key: string;
  namespace: string;
  local: string;
  name: string;
  attributes: Map<string, XmlAttribute>;
  text: string;
  elements: XmlElement[];
}

/** Compare the normalized XML of two parts and return semantic differences. */
export function diffXmlParts(
  before: Uint8Array,
  after: Uint8Array,
): XmlDifference[] {
  const differences: XmlDifference[] = [];
  const beforeRoot = parseXml(before);
  const afterRoot = parseXml(after);
  const beforePath = `/${beforeRoot.name}`;
  const afterPath = `/${afterRoot.name}`;
  if (beforeRoot.key === afterRoot.key) {
    compareElements(beforeRoot, afterRoot, beforePath, afterPath, differences);
  } else {
    differences.push({
      type: "removed",
      kind: "element",
      path: beforePath,
      name: beforeRoot.name,
    });
    differences.push({
      type: "added",
      kind: "element",
      path: afterPath,
      name: afterRoot.name,
    });
  }
  return sortDifferences(differences);
}

/** Compare every part of two PPTX archives and report only changed parts. */
export function diffPptxArchives(
  before: Uint8Array,
  after: Uint8Array,
): ArchiveDifferences {
  const beforeParts = unzipParts(before);
  const afterParts = unzipParts(after);
  const names = [
    ...new Set([...beforeParts.keys(), ...afterParts.keys()]),
  ].sort(compareText);
  const parts: ResavedPartDiff[] = [];
  let addedParts = 0;
  let removedParts = 0;
  let changedParts = 0;
  for (const name of names) {
    const source = beforeParts.get(name);
    const resaved = afterParts.get(name);
    if (source === undefined) {
      parts.push({ part: name, status: "added" });
      addedParts += 1;
      continue;
    }
    if (resaved === undefined) {
      parts.push({ part: name, status: "removed" });
      removedParts += 1;
      continue;
    }
    if (isXmlPart(name)) {
      const differences = diffXmlParts(source, resaved);
      if (differences.length) {
        parts.push({ part: name, status: "changed", differences });
        changedParts += 1;
      }
    } else if (!bytesEqual(source, resaved)) {
      parts.push({ part: name, status: "changed", binary: true });
      changedParts += 1;
    }
  }
  return {
    parts,
    summary: {
      parts: names.length,
      addedParts,
      removedParts,
      changedParts,
    },
  };
}

/**
 * Open and resave every PPTX below a directory with the desktop engine.
 * Sessions are windowless and always closed, and a failed file does not stop
 * the remaining presentations.
 */
export async function resavePptxDirectory(
  host: ResaveHost,
  engine: WindowsEngine,
  input: string,
): Promise<ResaveDiffReport> {
  const names = await listPptxFiles(input);
  const files: ResavedFileDiff[] = [];
  const summary: ResaveDiffSummary = {
    files: names.length,
    failures: 0,
    parts: 0,
    addedParts: 0,
    removedParts: 0,
    changedParts: 0,
    added: 0,
    removed: 0,
    changed: 0,
  };
  for (const file of names) {
    let source: Uint8Array | undefined;
    try {
      source = await readFile(join(input, ...file.split("/")));
      const resaved = await resave(host, engine, source);
      const archive = diffPptxArchives(source, resaved);
      files.push({
        file,
        sourceBytes: source.length,
        resavedBytes: resaved.length,
        parts: archive.parts,
      });
      summary.parts += archive.summary.parts;
      summary.addedParts += archive.summary.addedParts;
      summary.removedParts += archive.summary.removedParts;
      summary.changedParts += archive.summary.changedParts;
      for (const part of archive.parts) {
        for (const difference of part.differences ?? []) {
          summary[difference.type] += 1;
        }
      }
    } catch (error) {
      files.push({
        file,
        sourceBytes: source?.length ?? 0,
        resavedBytes: null,
        parts: [],
        error: failureOf(error),
      });
      summary.failures += 1;
    }
  }
  return { engine, input, files, summary };
}

async function resave(
  host: ResaveHost,
  engine: WindowsEngine,
  pptx: Uint8Array,
): Promise<Uint8Array> {
  const { sessionId } = await host.open(engine, { pptx, visible: false });
  let saved: Uint8Array | undefined;
  let failure: unknown;
  try {
    saved = await host.saveAs(engine, sessionId);
  } catch (error) {
    failure = error;
  }
  try {
    await host.close(engine, sessionId);
  } catch (error) {
    failure ??= error;
  }
  if (failure !== undefined) throw failure;
  if (saved === undefined) throw new Error("The engine did not save the file.");
  return saved;
}

async function listPptxFiles(input: string): Promise<string[]> {
  try {
    const entries = await readdir(input, {
      recursive: true,
      withFileTypes: true,
    });
    return entries
      .filter(
        (entry) =>
          entry.isFile() &&
          entry.name.toLowerCase().endsWith(".pptx") &&
          !entry.name.startsWith("~$"),
      )
      .map((entry) =>
        relative(input, join(entry.parentPath, entry.name))
          .split(sep)
          .join("/"),
      )
      .sort(compareText);
  } catch (error) {
    throw new EngineHostError("input", "Cannot list the PPTX directory.", {
      cause: error instanceof Error ? error.message : String(error),
    });
  }
}

function failureOf(error: unknown): { code: string; message: string } {
  if (error instanceof EngineHostError) {
    return { code: error.code, message: error.message };
  }
  return {
    code: "resave-diff",
    message: error instanceof Error ? error.message : String(error),
  };
}

function unzipParts(pptx: Uint8Array): Map<string, Uint8Array> {
  try {
    return new Map(Object.entries(unzipSync(pptx)));
  } catch (error) {
    throw new EngineHostError("invalid-pptx", "Cannot read the PPTX archive.", {
      cause: error instanceof Error ? error.message : String(error),
    });
  }
}

function isXmlPart(name: string): boolean {
  return /\.(?:xml|rels|vml)$/iu.test(name);
}

function bytesEqual(left: Uint8Array, right: Uint8Array): boolean {
  if (left.length !== right.length) return false;
  for (let index = 0; index < left.length; index += 1) {
    if (left[index] !== right[index]) return false;
  }
  return true;
}

function decodeXml(bytes: Uint8Array): string {
  if (bytes[0] === 0xff && bytes[1] === 0xfe) {
    return new TextDecoder("utf-16le").decode(bytes);
  }
  if (bytes[0] === 0xfe && bytes[1] === 0xff) {
    return new TextDecoder("utf-16be").decode(bytes);
  }
  return new TextDecoder("utf-8").decode(bytes);
}

function parseXml(bytes: Uint8Array): XmlElement {
  const parser = new SaxesParser({ xmlns: true });
  const stack: XmlElement[] = [];
  let root: XmlElement | undefined;
  let pending = "";

  const flush = (): void => {
    if (pending === "") return;
    const current = stack.at(-1);
    if (current) current.text += pending;
    pending = "";
  };

  parser.on("opentag", (tag) => {
    flush();
    const element: XmlElement = {
      key: expandedName(tag.uri, tag.local),
      namespace: tag.uri,
      local: tag.local,
      name: displayName(tag.uri, tag.local),
      attributes: new Map(),
      text: "",
      elements: [],
    };
    for (const attribute of Object.values(tag.attributes)) {
      if (attribute.uri === "http://www.w3.org/2000/xmlns/") continue;
      const key = expandedName(attribute.uri, attribute.local);
      element.attributes.set(key, {
        key,
        name: displayName(attribute.uri, attribute.local),
        value: normalizeAttributeValue(
          attribute.uri,
          attribute.local,
          attribute.value,
          tag.ns,
        ),
      });
    }
    const parent = stack.at(-1);
    if (parent) parent.elements.push(element);
    else root = element;
    stack.push(element);
  });

  parser.on("text", (value) => {
    pending += value;
  });
  parser.on("cdata", (value) => {
    pending += value;
  });
  parser.on("closetag", () => {
    flush();
    const element = stack.pop();
    if (!element) return;
    // Formatting whitespace between child elements is not content. Text-only
    // elements keep their exact text, including a meaningful space.
    if (element.elements.length && /^\s*$/u.test(element.text)) {
      element.text = "";
    }
  });
  parser.on("comment", () => undefined);
  parser.on("processinginstruction", () => undefined);
  parser.on("doctype", () => undefined);
  parser.write(decodeXml(bytes)).close();
  if (!root) throw new Error("The XML part is empty.");
  return root;
}

function normalizeAttributeValue(
  uri: string,
  local: string,
  value: string,
  namespaces: Record<string, string>,
): string {
  if (uri === markupCompatibilityNamespace) {
    if (local === "Ignorable") return normalizePrefixes(value, namespaces);
    if (
      local === "ProcessContent" ||
      local === "PreserveElements" ||
      local === "PreserveAttributes"
    ) {
      return normalizeQualifiedNames(value, namespaces);
    }
  }
  if (uri === "" && local === "Requires") {
    return normalizePrefixes(value, namespaces);
  }
  if (uri === xsiNamespace && local === "type") {
    return normalizeQualifiedNames(value, namespaces);
  }
  return value;
}

function normalizePrefixes(
  value: string,
  namespaces: Record<string, string>,
): string {
  return value
    .trim()
    .split(/\s+/u)
    .filter(Boolean)
    .map((prefix) => namespaces[prefix] ?? prefix)
    .sort(compareText)
    .join(" ");
}

function normalizeQualifiedNames(
  value: string,
  namespaces: Record<string, string>,
): string {
  return value
    .trim()
    .split(/\s+/u)
    .filter(Boolean)
    .map((name) => {
      const separator = name.indexOf(":");
      if (separator < 0) return expandedName("", name);
      const prefix = name.slice(0, separator);
      return expandedName(namespaces[prefix] ?? "", name.slice(separator + 1));
    })
    .sort(compareText)
    .join(" ");
}

function expandedName(uri: string, local: string): string {
  return uri ? `{${uri}}${local}` : local;
}

function displayName(uri: string, local: string): string {
  if (!uri) return local;
  const prefix = namespacePrefixes.get(uri);
  if (prefix !== undefined) return prefix ? `${prefix}:${local}` : local;
  return `{${uri}}${local}`;
}

function compareElements(
  before: XmlElement,
  after: XmlElement,
  beforePath: string,
  afterPath: string,
  differences: XmlDifference[],
): void {
  for (const [key, attribute] of before.attributes) {
    const resaved = after.attributes.get(key);
    if (resaved === undefined) {
      differences.push({
        type: "removed",
        kind: "attribute",
        path: afterPath,
        attribute: attribute.name,
        before: attribute.value,
      });
    } else if (resaved.value !== attribute.value) {
      differences.push({
        type: "changed",
        kind: "attribute",
        path: afterPath,
        attribute: resaved.name,
        before: attribute.value,
        after: resaved.value,
      });
    }
  }
  for (const [key, attribute] of after.attributes) {
    if (!before.attributes.has(key)) {
      differences.push({
        type: "added",
        kind: "attribute",
        path: afterPath,
        attribute: attribute.name,
        after: attribute.value,
      });
    }
  }
  if (before.text !== after.text) {
    differences.push({
      type:
        before.text === ""
          ? "added"
          : after.text === ""
            ? "removed"
            : "changed",
      kind: "text",
      path: afterPath,
      ...(before.text === "" ? {} : { before: before.text }),
      ...(after.text === "" ? {} : { after: after.text }),
    });
  }
  const beforePaths = childPaths(before, beforePath);
  const afterPaths = childPaths(after, afterPath);
  const beforeIdentities = identityKeys(before, before.elements);
  const afterIdentities = identityKeys(after, after.elements);
  const beforeByIdentity = new Map<string, XmlElement>();
  for (const [element, identity] of beforeIdentities) {
    beforeByIdentity.set(identity, element);
  }
  const matchedBefore = new Set<XmlElement>();
  const matchedAfter = new Set<XmlElement>();
  const pairs: [XmlElement, XmlElement][] = [];
  for (const element of after.elements) {
    const identity = afterIdentities.get(element);
    const counterpart = identity ? beforeByIdentity.get(identity) : undefined;
    if (counterpart === undefined || matchedBefore.has(counterpart)) continue;
    matchedBefore.add(counterpart);
    matchedAfter.add(element);
    pairs.push([counterpart, element]);
  }
  const remainingBefore = before.elements.filter(
    (element) => !matchedBefore.has(element),
  );
  const remainingAfter = after.elements.filter(
    (element) => !matchedAfter.has(element),
  );
  for (const [left, right] of longestCommonSubsequence(
    remainingBefore,
    remainingAfter,
    (left, right) => {
      const beforeIdentity = beforeIdentities.get(left);
      const afterIdentity = afterIdentities.get(right);
      if (beforeIdentity !== undefined || afterIdentity !== undefined) {
        return beforeIdentity !== undefined && beforeIdentity === afterIdentity;
      }
      return left.key === right.key;
    },
  )) {
    const beforeElement = remainingBefore[left]!;
    const afterElement = remainingAfter[right]!;
    matchedBefore.add(beforeElement);
    matchedAfter.add(afterElement);
    pairs.push([beforeElement, afterElement]);
  }
  for (const [beforeElement, afterElement] of pairs) {
    compareElements(
      beforeElement,
      afterElement,
      beforePaths.get(beforeElement)!,
      afterPaths.get(afterElement)!,
      differences,
    );
  }
  for (const element of before.elements) {
    if (matchedBefore.has(element)) continue;
    differences.push({
      type: "removed",
      kind: "element",
      path: beforePaths.get(element)!,
      name: element.name,
    });
  }
  for (const element of after.elements) {
    if (matchedAfter.has(element)) continue;
    differences.push({
      type: "added",
      kind: "element",
      path: afterPaths.get(element)!,
      name: element.name,
    });
  }
}

function childPaths(
  parent: XmlElement,
  parentPath: string,
): Map<XmlElement, string> {
  const totals = new Map<string, number>();
  for (const child of parent.elements) {
    totals.set(child.key, (totals.get(child.key) ?? 0) + 1);
  }
  const seen = new Map<string, number>();
  const paths = new Map<XmlElement, string>();
  for (const child of parent.elements) {
    const total = totals.get(child.key) ?? 1;
    const index = (seen.get(child.key) ?? 0) + 1;
    seen.set(child.key, index);
    const segment = total > 1 ? `${child.name}[${index}]` : child.name;
    paths.set(child, `${parentPath}/${segment}`);
  }
  return paths;
}

// Collections that the OPC or markup-compatibility schemas treat as sets can
// be serialized in any order. Match their members by schema identity so a
// reorder is not reported as dozens of rewritten attributes.
function identityKeys(
  parent: XmlElement,
  elements: readonly XmlElement[],
): Map<XmlElement, string> {
  const identities = new Map<XmlElement, string>();
  const counts = new Map<string, Map<string, number>>();
  for (const element of elements) {
    const attribute = identityAttribute(parent, element);
    const value = attribute
      ? element.attributes.get(attribute)?.value
      : undefined;
    if (attribute === undefined || value === undefined) continue;
    const group = `${element.key}\u0000${attribute}`;
    const values = counts.get(group) ?? new Map<string, number>();
    values.set(value, (values.get(value) ?? 0) + 1);
    counts.set(group, values);
  }
  for (const element of elements) {
    const attribute = identityAttribute(parent, element);
    const value = attribute
      ? element.attributes.get(attribute)?.value
      : undefined;
    if (attribute === undefined || value === undefined) continue;
    if ((counts.get(`${element.key}\u0000${attribute}`)?.get(value) ?? 0) > 1) {
      continue;
    }
    identities.set(element, `${element.key}\u0000${attribute}\u0000${value}`);
  }
  return identities;
}

function identityAttribute(
  parent: XmlElement,
  element: XmlElement,
): string | undefined {
  if (parent.key === expandedName(contentTypesNamespace, "Types")) {
    if (element.key === expandedName(contentTypesNamespace, "Default")) {
      return "Extension";
    }
    if (element.key === expandedName(contentTypesNamespace, "Override")) {
      return "PartName";
    }
  }
  if (
    parent.key ===
      expandedName(packageRelationshipNamespace, "Relationships") &&
    element.key === expandedName(packageRelationshipNamespace, "Relationship")
  ) {
    return "Id";
  }
  if (
    parent.local === "extLst" &&
    element.local === "ext" &&
    element.namespace === parent.namespace
  ) {
    return "uri";
  }
  return undefined;
}

function longestCommonSubsequence<T>(
  left: readonly T[],
  right: readonly T[],
  equal: (left: T, right: T) => boolean,
): [number, number][] {
  const lengths = Array.from({ length: left.length + 1 }, () =>
    Array.from({ length: right.length + 1 }, () => 0),
  );
  for (let i = left.length - 1; i >= 0; i -= 1) {
    for (let j = right.length - 1; j >= 0; j -= 1) {
      lengths[i]![j] = equal(left[i]!, right[j]!)
        ? lengths[i + 1]![j + 1]! + 1
        : Math.max(lengths[i + 1]![j]!, lengths[i]![j + 1]!);
    }
  }
  const pairs: [number, number][] = [];
  let i = 0;
  let j = 0;
  while (i < left.length && j < right.length) {
    if (equal(left[i]!, right[j]!)) {
      pairs.push([i, j]);
      i += 1;
      j += 1;
    } else if (lengths[i + 1]![j]! >= lengths[i]![j + 1]!) {
      i += 1;
    } else {
      j += 1;
    }
  }
  return pairs;
}

const kindOrder: Record<XmlDifferenceKind, number> = {
  element: 0,
  attribute: 1,
  text: 2,
};
const typeOrder: Record<XmlDifferenceType, number> = {
  removed: 0,
  added: 1,
  changed: 2,
};

function sortDifferences(differences: XmlDifference[]): XmlDifference[] {
  return differences.sort(
    (left, right) =>
      compareText(left.path, right.path) ||
      kindOrder[left.kind] - kindOrder[right.kind] ||
      typeOrder[left.type] - typeOrder[right.type] ||
      compareText(
        left.attribute ?? left.name ?? "",
        right.attribute ?? right.name ?? "",
      ) ||
      compareText(left.before ?? "", right.before ?? "") ||
      compareText(left.after ?? "", right.after ?? ""),
  );
}

function compareText(left: string, right: string): number {
  return left < right ? -1 : left > right ? 1 : 0;
}
