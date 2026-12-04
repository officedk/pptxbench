import { SaxesParser, type SaxesTagNS } from "saxes";

export const ns = {
  contentTypes: "http://schemas.openxmlformats.org/package/2006/content-types",
  packageRels: "http://schemas.openxmlformats.org/package/2006/relationships",
  rels: "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
  p: "http://schemas.openxmlformats.org/presentationml/2006/main",
  a: "http://schemas.openxmlformats.org/drawingml/2006/main",
  c: "http://schemas.openxmlformats.org/drawingml/2006/chart",
  mc: "http://schemas.openxmlformats.org/markup-compatibility/2006",
  morph: "http://schemas.microsoft.com/office/powerpoint/2015/09/main",
} as const;
const strict = new Map<string, string>([
  ["http://purl.oclc.org/ooxml/officeDocument/relationships", ns.rels],
  ["http://purl.oclc.org/ooxml/presentationml/main", ns.p],
  ["http://purl.oclc.org/ooxml/drawingml/main", ns.a],
  ["http://purl.oclc.org/ooxml/drawingml/chart", ns.c],
]);

export type Xml = {
  uri: string;
  local: string;
  attributes: SaxesTagNS["attributes"];
  children: Xml[];
  text: string;
};

export function attribute(node: Xml, name: string, uri = "") {
  return Object.values(node.attributes).find(
    (value) =>
      value.local === name && (strict.get(value.uri) ?? value.uri) === uri,
  )?.value;
}

export function is(node: Xml, uri: string, local: string) {
  return node.uri === uri && node.local === local;
}

export function parseXml(bytes: Uint8Array): Xml {
  const encoding =
    bytes[0] === 0xff && bytes[1] === 0xfe
      ? "utf-16le"
      : bytes[0] === 0xfe && bytes[1] === 0xff
        ? "utf-16be"
        : "utf-8";
  const input = new TextDecoder(encoding, { fatal: true }).decode(bytes);
  const parser = new SaxesParser({ xmlns: true });
  const roots: Xml[] = [];
  const stack: Xml[] = [];
  parser.on("doctype", () => {
    throw new Error("Unexpected document type declaration");
  });
  parser.on("opentag", (tag) => {
    const node: Xml = {
      uri: strict.get(tag.uri) ?? tag.uri,
      local: tag.local,
      attributes: tag.attributes,
      children: [],
      text: "",
    };
    (stack.at(-1)?.children ?? roots).push(node);
    stack.push(node);
  });
  const readText = (text: string) => {
    const node = stack.at(-1);
    if (node) node.text += text;
  };
  parser.on("text", readText);
  parser.on("cdata", readText);
  parser.on("closetag", () => {
    stack.pop();
  });
  parser.write(input).close();
  if (!roots[0]) throw new Error("Missing XML root element");
  return roots[0];
}

/** Markup compatibility alternatives represent the same object. Prefer the
 * first choice, or the fallback when the part has only a fallback. */
export function contentChildren(node: Xml): Xml[] {
  if (!is(node, ns.mc, "AlternateContent")) return node.children;
  const choice =
    node.children.find((child) => is(child, ns.mc, "Choice")) ??
    node.children.find((child) => is(child, ns.mc, "Fallback"));
  return choice?.children ?? [];
}

export function* descendants(root: Xml): Generator<Xml> {
  const pending = [root];
  while (pending.length) {
    const node = pending.pop()!;
    yield node;
    const children = contentChildren(node);
    for (let i = children.length - 1; i >= 0; i--) pending.push(children[i]!);
  }
}
