import { z } from "zod";

export const groupKeySchema = z
  .string()
  .min(1)
  .refine(
    (key) => !/[\\/\0]/u.test(key) && ![".", "..", "__proto__"].includes(key),
    "Invalid group directory",
  );
export const pageNumberSchema = z.int().positive();
export const sizeSchema = z.strictObject({
  width: pageNumberSchema,
  height: pageNumberSchema,
});

export const capabilityTags = [
  "text",
  "layout",
  "shape",
  "paint",
  "image",
  "table",
  "chart",
] as const;
export const capabilityTagSchema = z.enum(capabilityTags);
export type CapabilityTag = z.infer<typeof capabilityTagSchema>;

export const selectedPagesSchema = z
  .array(
    z.union([
      pageNumberSchema,
      z.strictObject({
        page: pageNumberSchema,
        tags: z.array(capabilityTagSchema).optional(),
      }),
    ]),
  )
  .min(1)
  .refine(
    (entries) =>
      new Set(
        entries.map((entry) =>
          typeof entry === "number" ? entry : entry.page,
        ),
      ).size === entries.length,
    "Duplicate slide number",
  );
