export {
  readInputTree,
  readSuiteInputTrees,
  type InputTree,
} from "./input-tree.ts";
export {
  capabilityTags,
  capabilityTagSchema,
  groupKeySchema,
  pageNumberSchema,
  selectedPagesSchema,
  sizeSchema,
  type CapabilityTag,
} from "./manifest.ts";
export { decodePng, inspectPng, type Capture, type ImageIssue } from "./png.ts";
export {
  compareFrame,
  createFrameComparator,
  pageMetric,
  suitePageMetric,
  type FrameComparison,
} from "./compare.ts";
export { maxHotspots, type Hotspot } from "./hotspots.ts";
export { drawComparison } from "./figure.ts";
export { link, renderMarkdown, table, text } from "./markdown.ts";
export { publishOutput } from "./publish-output.ts";
export { type Size } from "./tiles.ts";
export { matchFontSelections } from "./ooxml/fonts.ts";
export { matchShapeGeometry } from "./ooxml/geometry.ts";
export { probeOoxml, type OoxmlProbe } from "./ooxml/index.ts";
export {
  emptyOoxmlStructure,
  matchParagraphs,
  type OoxmlStructure,
} from "./ooxml/structure.ts";
