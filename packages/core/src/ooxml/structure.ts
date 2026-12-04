import {
  attribute,
  contentChildren,
  descendants,
  is,
  ns,
  type Xml,
} from "./xml.ts";

export type OoxmlStructure = {
  slides: number;
  slideMasters: number;
  slideLayouts: number;
  textCharacters: number;
  textParagraphs: number;
  fontSelections: number;
  locatedShapes: number;
  tables: number;
  tableCells: number;
  charts: number;
  chartSeries: number;
  transitionSlides: number;
  morphSlides: number;
  morphNamedShapes: number;
  timingClickNodes: number;
};

export function emptyOoxmlStructure(): OoxmlStructure {
  return {
    slides: 0,
    slideMasters: 0,
    slideLayouts: 0,
    textCharacters: 0,
    textParagraphs: 0,
    fontSelections: 0,
    locatedShapes: 0,
    tables: 0,
    tableCells: 0,
    charts: 0,
    chartSeries: 0,
    transitionSlides: 0,
    morphSlides: 0,
    morphNamedShapes: 0,
    timingClickNodes: 0,
  };
}

export function paragraph(node: Xml) {
  let value = "";
  for (const item of descendants(node)) {
    if (is(item, ns.a, "t")) value += item.text;
    else if (is(item, ns.a, "br")) value += " ";
  }
  return value.replace(/\s+/gu, " ").trim();
}

function isClickNode(node: Xml) {
  if (!is(node, ns.p, "cTn")) return false;
  const nodeType = attribute(node, "nodeType");
  if (nodeType === "clickPar" || nodeType === "clickEffect") return true;
  return node.children.some(
    (list) =>
      is(list, ns.p, "stCondLst") &&
      list.children.some(
        (condition) =>
          is(condition, ns.p, "cond") &&
          attribute(condition, "evt") === "onClick",
      ),
  );
}

function countClickSteps(timing: Xml): number {
  let steps = 0;
  const pending = [timing];
  while (pending.length) {
    const node = pending.pop()!;
    if (isClickNode(node)) {
      // A click container may wrap multiple effects that run on that same click.
      steps++;
    } else {
      for (const child of contentChildren(node)) pending.push(child);
    }
  }
  return steps;
}

export function measureSlide(
  root: Xml,
  counts: OoxmlStructure,
  paragraphs: string[],
) {
  let hasTransition = false;
  let hasMorph = false;
  for (const node of descendants(root)) {
    if (is(node, ns.a, "p")) {
      const value = paragraph(node);
      if (value) {
        paragraphs.push(value);
        counts.textCharacters += Array.from(value).length;
        counts.textParagraphs++;
      }
    } else if (is(node, ns.a, "tbl")) counts.tables++;
    else if (is(node, ns.a, "tc")) counts.tableCells++;
    else if (
      node.local === "cNvPr" &&
      (node.uri === ns.p || node.uri === ns.a)
    ) {
      if (attribute(node, "name")?.startsWith("!!")) counts.morphNamedShapes++;
    } else if (is(node, ns.p, "transition")) {
      hasTransition = true;
      hasMorph ||= Array.from(descendants(node)).some((child) =>
        is(child, ns.morph, "morph"),
      );
    } else if (is(node, ns.p, "timing")) {
      counts.timingClickNodes += countClickSteps(node);
    }
  }
  if (hasTransition) counts.transitionSlides++;
  if (hasMorph) counts.morphSlides++;
}

/** Match normalized paragraphs as a multiset, so one surviving instance of a
 * repeated paragraph counts once. A source without paragraphs has no rate. */
export function matchParagraphs(
  source: readonly string[],
  candidate: readonly string[],
) {
  const remaining = new Map<string, number>();
  for (const value of candidate)
    remaining.set(value, (remaining.get(value) ?? 0) + 1);
  let matched = 0;
  for (const value of source) {
    const count = remaining.get(value) ?? 0;
    if (!count) continue;
    remaining.set(value, count - 1);
    matched++;
  }
  return {
    matched,
    original: source.length,
    rate: source.length ? matched / source.length : null,
  };
}
