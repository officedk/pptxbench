import { attribute, contentChildren, is, ns, type Xml } from "./xml.ts";

export function child(node: Xml | null, uri: string, local: string) {
  return node?.children.find((item) => is(item, uri, local)) ?? null;
}

export function* shapeTree(node: Xml | null): Generator<Xml> {
  if (!node) return;
  for (const item of contentChildren(node)) {
    if (is(item, ns.mc, "AlternateContent")) yield* shapeTree(item);
    else if (
      item.uri === ns.p &&
      ["sp", "pic", "cxnSp", "graphicFrame", "grpSp", "contentPart"].includes(
        item.local,
      )
    )
      yield item;
  }
}

export function slideShapeTree(root: Xml | null) {
  return child(child(root, ns.p, "cSld"), ns.p, "spTree");
}

export function nonvisual(shape: Xml) {
  return (
    shape.children.find(
      ({ uri, local }) =>
        uri === ns.p && local.startsWith("nv") && local.endsWith("Pr"),
    ) ?? null
  );
}

export function placeholder(shape: Xml) {
  const ph = child(child(nonvisual(shape), ns.p, "nvPr"), ns.p, "ph");
  return ph
    ? {
        type: attribute(ph, "type") ?? "obj",
        index: Number(attribute(ph, "idx") ?? 0),
      }
    : null;
}

export function placeholderRole(type: string) {
  switch (type) {
    case "ctrTitle":
      return "title";
    case "obj":
    case "subTitle":
    case "pic":
    case "chart":
    case "tbl":
    case "dgm":
    case "clipArt":
    case "media":
      return "body";
    default:
      return type;
  }
}

function placeholders(root: Xml | null) {
  return Array.from(shapeTree(slideShapeTree(root))).flatMap((shape) => {
    const ph = placeholder(shape);
    return ph ? [{ shape, ...ph }] : [];
  });
}

export function createPlaceholderResolver(
  layout: Xml | null,
  master: Xml | null,
) {
  const layoutPlaceholders = placeholders(layout);
  const masterPlaceholders = placeholders(master);
  return (shape: Xml) => {
    const ph = placeholder(shape);
    if (!ph) return { layout: null, master: null, role: null };
    // A slide binds to the layout by index. Type disambiguates documents
    // whose exporters emit more than one placeholder with the same index.
    const sameIndex = layoutPlaceholders.filter(
      ({ index }) => index === ph.index,
    );
    const layoutMatch =
      sameIndex.find(({ type }) => type === ph.type) ??
      (sameIndex.length === 1 ? sameIndex[0] : undefined);
    const role = placeholderRole(layoutMatch?.type ?? ph.type);
    const sameRole = masterPlaceholders.filter(
      ({ type }) => placeholderRole(type) === role,
    );
    const masterMatch =
      sameRole.find(
        ({ index }) => index === (layoutMatch?.index ?? ph.index),
      ) ??
      sameRole.find(({ type }) => type === role) ??
      sameRole[0];
    return {
      layout: layoutMatch?.shape ?? null,
      master: masterMatch?.shape ?? null,
      role,
    };
  };
}
