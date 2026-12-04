import { child, nonvisual, placeholder } from "./shapes.ts";
import { paragraph } from "./structure.ts";
import { attribute, descendants, is, ns, type Xml } from "./xml.ts";

type Box = { x: number; y: number; cx: number; cy: number };
type Point = { x: number; y: number };
type CoordinateSpace = (x: number, y: number) => Point;
type ShapeGeometry = {
  kind: string;
  placeholder: string | null;
  continuityName: string | null;
  text: string | null;
  box: Box | null;
};

export const pageCoordinates: CoordinateSpace = (x, y) => ({ x, y });
const emuPerPoint = 12_700;

function transform(shape: Xml | null) {
  return (
    child(shape, ns.p, "xfrm") ??
    child(
      child(shape, ns.p, shape?.local === "grpSp" ? "grpSpPr" : "spPr"),
      ns.a,
      "xfrm",
    )
  );
}

function readPair(node: Xml | null, first: string, second: string) {
  if (!node) return null;
  const a = attribute(node, first);
  const b = attribute(node, second);
  if (!a || !b || !/^-?\d+$/u.test(a) || !/^-?\d+$/u.test(b)) return null;
  const x = Number(a);
  const y = Number(b);
  return Number.isSafeInteger(x) && Number.isSafeInteger(y) ? { x, y } : null;
}

function offset(transforms: readonly (Xml | null)[], local: string) {
  for (const item of transforms) {
    const point = readPair(child(item, ns.a, local), "x", "y");
    if (point) return point;
  }
  return null;
}

function extent(transforms: readonly (Xml | null)[], local: string) {
  for (const item of transforms) {
    const point = readPair(child(item, ns.a, local), "cx", "cy");
    if (point && point.x >= 0 && point.y >= 0) return point;
  }
  return null;
}

function groupCoordinates(
  xfrm: Xml | null,
  box: Box | null,
  parent: CoordinateSpace,
): CoordinateSpace {
  const innerOffset = offset([xfrm], "chOff");
  const innerExtent = extent([xfrm], "chExt");
  if (!xfrm || !box || !innerOffset || !innerExtent) return parent;
  const rotation = Number(attribute(xfrm, "rot"));
  const angle = Number.isSafeInteger(rotation)
    ? (rotation * Math.PI) / 10_800_000
    : 0;
  const cos = Math.cos(angle);
  const sin = Math.sin(angle);
  const flipH = ["1", "true"].includes(attribute(xfrm, "flipH") ?? "");
  const flipV = ["1", "true"].includes(attribute(xfrm, "flipV") ?? "");
  const scaleX =
    (innerExtent.x ? box.cx / innerExtent.x : 1) * (flipH ? -1 : 1);
  const scaleY =
    (innerExtent.y ? box.cy / innerExtent.y : 1) * (flipV ? -1 : 1);
  const centerX = box.x + box.cx / 2;
  const centerY = box.y + box.cy / 2;
  return (x, y) => {
    const dx = (x - innerOffset.x - innerExtent.x / 2) * scaleX;
    const dy = (y - innerOffset.y - innerExtent.y / 2) * scaleY;
    return parent(centerX + dx * cos - dy * sin, centerY + dx * sin + dy * cos);
  };
}

// The four transform components describe the object's nominal box. Ancestor
// group transforms put its corners in a shared coordinate system on the slide.
function projectBox({ x, y, cx, cy }: Box, space: CoordinateSpace): Box {
  const corners = [
    space(x, y),
    space(x + cx, y),
    space(x, y + cy),
    space(x + cx, y + cy),
  ];
  const xs = corners.map((point) => point.x);
  const ys = corners.map((point) => point.y);
  const left = Math.min(...xs);
  const top = Math.min(...ys);
  return {
    x: Math.round(left),
    y: Math.round(top),
    cx: Math.round(Math.max(...xs) - left),
    cy: Math.round(Math.max(...ys) - top),
  };
}

function shapeKind(shape: Xml) {
  if (!is(shape, ns.p, "graphicFrame")) return shape.local;
  const data = child(child(shape, ns.a, "graphic"), ns.a, "graphicData");
  if (child(data, ns.a, "tbl")) return "table";
  if (child(data, ns.c, "chart")) return "chart";
  return shape.local;
}

export function measureShapeGeometry(
  shape: Xml,
  inherited: { layout: Xml | null; master: Xml | null },
  space: CoordinateSpace,
): { geometry: ShapeGeometry; children: CoordinateSpace } {
  const local = transform(shape);
  const transforms = [
    local,
    transform(inherited.layout),
    transform(inherited.master),
  ];
  const origin = offset(transforms, "off");
  const size = extent(transforms, "ext");
  const box = origin && size ? { ...origin, cx: size.x, cy: size.y } : null;
  // A slide can omit the type when its index identifies a layout placeholder.
  const ph =
    (inherited.layout && placeholder(inherited.layout)) ?? placeholder(shape);
  const rawName = attribute(
    child(nonvisual(shape), ns.p, "cNvPr") ?? shape,
    "name",
  )?.trim();
  const kind = shapeKind(shape);
  const text =
    kind === "grpSp"
      ? ""
      : Array.from(descendants(shape))
          .filter((node) => is(node, ns.a, "p"))
          .map(paragraph)
          .filter(Boolean)
          .join(" ")
          .normalize();
  return {
    geometry: {
      kind,
      placeholder: ph && JSON.stringify([ph.type, ph.index]),
      continuityName: rawName?.startsWith("!!")
        ? rawName.slice(2).trim() || null
        : null,
      text: text || null,
      box: box && projectBox(box, space),
    },
    children: kind === "grpSp" ? groupCoordinates(local, box, space) : space,
  };
}

function* matchedObjects(
  source: readonly ShapeGeometry[],
  candidate: readonly ShapeGeometry[],
) {
  const keys = [
    (object: ShapeGeometry) => object.placeholder,
    (object: ShapeGeometry) => object.continuityName,
    (object: ShapeGeometry) =>
      object.text && JSON.stringify([object.kind, object.text]),
    (object: ShapeGeometry) => object.kind,
  ];
  const sourceUsed = new Set<number>();
  const candidateUsed = new Set<number>();
  // Finish each priority across the slide before weaker anchors can claim
  // a candidate. Repeated keys are consumed in slide-tree order.
  for (const getKey of keys) {
    const available = new Map<string, number[]>();
    for (let index = candidate.length - 1; index >= 0; index--) {
      if (candidateUsed.has(index)) continue;
      const key = getKey(candidate[index]!);
      if (!key) continue;
      const indexes = available.get(key) ?? [];
      indexes.push(index);
      available.set(key, indexes);
    }
    for (const [index, object] of source.entries()) {
      if (sourceUsed.has(index)) continue;
      const key = getKey(object);
      if (!key) continue;
      const paired = available.get(key)?.pop();
      if (paired === undefined) continue;
      sourceUsed.add(index);
      candidateUsed.add(paired);
      yield [object, candidate[paired]!] as const;
    }
  }
}

/** Measure source objects against same-slide pairs. Missing candidate objects
 * count against coverage within 1 pt. Maximum deviation uses located pairs. */
export function matchShapeGeometry(
  source: readonly ({ shapes: readonly ShapeGeometry[] } | null)[],
  candidate: readonly ({ shapes: readonly ShapeGeometry[] } | null)[],
) {
  let original = 0;
  let withinTolerance = 0;
  let maxDifference: number | null = null;
  for (const [index, page] of source.entries()) {
    if (!page) continue;
    original += page.shapes.filter(({ box }) => box !== null).length;
    for (const [before, after] of matchedObjects(
      page.shapes,
      candidate[index]?.shapes ?? [],
    )) {
      if (!before.box || !after.box) continue;
      const difference = Math.max(
        Math.abs(before.box.x - after.box.x),
        Math.abs(before.box.y - after.box.y),
        Math.abs(before.box.cx - after.box.cx),
        Math.abs(before.box.cy - after.box.cy),
      );
      if (difference <= emuPerPoint) withinTolerance++;
      maxDifference = Math.max(maxDifference ?? 0, difference);
    }
  }
  return {
    withinTolerance,
    original,
    rate: original ? withinTolerance / original : null,
    maxDeviationPt: maxDifference === null ? null : maxDifference / emuPerPoint,
  };
}
