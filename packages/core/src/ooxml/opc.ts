import { posix as path } from "node:path";

import { attribute, is, ns, parseXml } from "./xml.ts";

export const contentTypesPart = "[Content_Types].xml";
export const rootRels = "_rels/.rels";
export const relationshipContentType =
  "application/vnd.openxmlformats-package.relationships+xml";

// ECMA-376 OPC ST_ContentType allows MIME tokens and optional quoted parameters.
const mediaToken = /[A-Za-z0-9!#$%&'*+.^_`|~-]+/u.source;
const quotedParameter = /"(?:[\t\n\r !#-~\u00a0-\u00ff]|\\["\x7f])*"/u.source;
const mediaType = new RegExp(
  String.raw`^${mediaToken}/${mediaToken}(?:[\t\n\r ]*;[\t\n\r ]*${mediaToken}=(?:${mediaToken}|${quotedParameter}))*$`,
  "u",
);

export function partKey(name: string): string {
  return name
    .split("/")
    .map((segment) => {
      const decoded = decodeURIComponent(segment);
      if (/[/\\\0]/u.test(decoded) || decoded === "." || decoded === "..")
        throw new Error(`Invalid package part name ${name}`);
      return decoded.replace(/[A-Z]/gu, (letter) => letter.toLowerCase());
    })
    .join("/");
}

export function isRelationshipPart(name: string): boolean {
  return name === rootRels || /(?:^|\/)_rels\/[^/]+\.rels$/u.test(name);
}

export function readContentTypes(bytes: Uint8Array) {
  const root = parseXml(bytes);
  if (!is(root, ns.contentTypes, "Types"))
    throw new Error("Invalid Types root");
  const defaults = new Map<string, string>();
  const overrides = new Map<string, string>();
  for (const node of root.children) {
    const value = attribute(node, "ContentType");
    if (!value || !mediaType.test(value) || node.children.length)
      throw new Error("Invalid content type declaration");
    if (is(node, ns.contentTypes, "Default")) {
      const extension = attribute(node, "Extension")?.toLowerCase();
      if (!extension || /[\s./\\]/u.test(extension) || defaults.has(extension))
        throw new Error("Invalid or duplicate content type extension");
      defaults.set(extension, value);
    } else if (is(node, ns.contentTypes, "Override")) {
      const name = attribute(node, "PartName");
      if (!name || !name.startsWith("/"))
        throw new Error("Invalid override part name");
      const key = partKey(name.slice(1));
      if (overrides.has(key))
        throw new Error("Duplicate content type override");
      overrides.set(key, value);
    } else {
      throw new Error("Invalid content type declaration");
    }
  }
  return {
    overrides,
    lookup: (key: string) =>
      overrides.get(key) ?? defaults.get(path.basename(key).split(".").at(-1)!),
  };
}

export type Relation = {
  id: string;
  type: string;
  target: string;
  part?: string;
};
export type MissingTarget = {
  relationshipPart: string;
  id: string;
  target: string;
  resolvedPart?: string;
};

function resolveTarget(source: string, target: string) {
  const name = target.split("#", 1)[0]!;
  if (!name) return source || undefined;
  if (/^(?:[A-Za-z][A-Za-z0-9+.-]*:|\/\/)|[?\\]/u.test(name)) return undefined;
  const resolved = path.normalize(
    name.startsWith("/")
      ? name.slice(1)
      : path.join(path.dirname(source), name),
  );
  try {
    return partKey(resolved);
  } catch {
    return undefined;
  }
}

export function readRelationships(key: string, bytes: Uint8Array) {
  const source =
    key === rootRels ? "" : key.replace(/(^|\/)_rels\/([^/]+)\.rels$/u, "$1$2");
  const root = parseXml(bytes);
  if (!is(root, ns.packageRels, "Relationships"))
    throw new Error("Invalid Relationships root");
  const relations = new Map<string, Relation>();
  for (const node of root.children) {
    const id = attribute(node, "Id");
    const type = attribute(node, "Type");
    const target = attribute(node, "Target");
    const mode = attribute(node, "TargetMode") ?? "Internal";
    if (
      !is(node, ns.packageRels, "Relationship") ||
      !id ||
      relations.has(id) ||
      !type ||
      !target ||
      node.children.length ||
      (mode !== "Internal" && mode !== "External")
    )
      throw new Error("Invalid or duplicate relationship");
    if (mode === "External") {
      relations.set(id, { id, type, target });
      continue;
    }
    const part = resolveTarget(source, target);
    relations.set(
      id,
      part === undefined
        ? { id, type, target, part: "" }
        : { id, type, target, part },
    );
  }
  return { source, relations };
}

export function hasRelationshipType(relation: Relation, type: string) {
  return (
    relation.type === `${ns.rels}/${type}` ||
    relation.type ===
      `http://purl.oclc.org/ooxml/officeDocument/relationships/${type}`
  );
}
