import { capabilityTagSchema, maxHotspots, pageMetric } from "@pptxbench/core";
import { z } from "zod";

import type { GroupLabel } from "../input.ts";

const text = z.string().min(1);
const page = z.number().int().positive();
const distance = z.number().min(0).max(1);
const size = z.object({ width: page, height: page });
const capture = z.discriminatedUnion("status", [
  z.object({ page, status: z.literal("ok"), asset: text }),
  z.object({ page, status: z.literal("missing"), reason: text.optional() }),
  z.object({ page, status: z.literal("invalid-png") }),
  z.object({ page, status: z.literal("size-mismatch"), actual: size }),
]);
const sppd = pageMetric({ width: 16, height: 9 });
const hotspot = z.strictObject({
  left: z.int().nonnegative(),
  top: z.int().nonnegative(),
  right: z.int().positive(),
  bottom: z.int().positive(),
});
export const reportSchema = z.strictObject({
  benchmarkVersion: text,
  metric: z.strictObject({
    id: z.literal(sppd.id),
    columns: page.max(sppd.columns),
    rows: page.max(sppd.rows),
    weights: z.strictObject({
      fineAa: z.literal(sppd.weights.fineAa),
      orient: z.literal(sppd.weights.orient),
      pyramid: z.literal(sppd.weights.pyramid),
    }),
    fgNormAlpha: z.literal(sppd.fgNormAlpha),
    poolingExponent: z.literal(sppd.poolingExponent),
  }),
  inputSha256: z.string().regex(/^[a-f0-9]{64}$/u),
  sample: text,
  size,
  pages: z.array(page).min(1),
  pageTags: z
    .record(z.string().regex(/^[1-9]\d*$/u), z.array(capabilityTagSchema))
    .optional(),
  groups: z
    .array(
      z.object({
        id: text,
        name: text,
        version: text,

        label: text.optional(),
        note: text.optional(),
        pages: z.array(capture),
      }),
    )
    .min(2),
  pairs: z.array(
    z.strictObject({
      left: text,
      right: text,
      distance: distance.nullable(),
      coverage: z.object({ compared: z.int().nonnegative(), selected: page }),
      pages: z.array(
        z.strictObject({
          page,
          distance,
          hotspots: z.array(hotspot).max(maxHotspots),
          figure: text,
        }),
      ),
    }),
  ),
});
export type Report = z.infer<typeof reportSchema>;

export function groupLabel(group: GroupLabel): string {
  return [group.name, group.version, group.label].filter(Boolean).join(" ");
}
// Paths use positions, not display labels. Two labels can be identical or include
// Markdown syntax, path separators, or characters unavailable on another OS.
export const originalAsset = (group: number, slide: number) =>
  `assets/originals/${group + 1}/${slide}.png`;
export const figureAsset = (a: number, b: number, slide: number) =>
  `assets/comparisons/${a + 1}-${b + 1}/${slide}.png`;
