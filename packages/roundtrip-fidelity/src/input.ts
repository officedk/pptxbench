import {
  groupKeySchema,
  pageNumberSchema,
  selectedPagesSchema,
  sizeSchema,
  type InputTree,
} from "@pptxbench/core";
import { z } from "zod";

const label = z.string().trim().min(1);
const participant = {
  name: label,
  version: label,
  note: label,
  failures: z
    .array(z.strictObject({ page: pageNumberSchema, reason: label }))
    .optional(),
};
const manifestSchema = z.strictObject({
  case: label,
  size: sizeSchema,
  pages: selectedPagesSchema,
  referenceEngine: z.strictObject(participant),
  groups: z
    .record(
      groupKeySchema.refine(
        (key) => key.toLowerCase() !== "source",
        "Reserved group directory",
      ),
      z.strictObject({ ...participant, conversionFailure: label.optional() }),
    )
    .refine(
      (groups) => Object.keys(groups).length >= 1,
      "Expected at least one group",
    ),
});

function validateFailures(
  failures: { page: number; reason: string }[] | undefined,
  pages: readonly number[],
  label: string,
) {
  const seen = new Set<number>();
  for (const { page } of failures ?? []) {
    if (!pages.includes(page) || seen.has(page))
      throw new Error(
        `Invalid or duplicate export failure for slide ${page} in ${label}`,
      );
    seen.add(page);
  }
}

export function retainInputFile(name: string): boolean {
  return (
    name === "case.json" ||
    name === "source.pptx" ||
    /^candidates\/[^/]+\/rebuilt\.pptx$/u.test(name) ||
    /^renders\/[^/]+\/[^/]+\.png$/u.test(name)
  );
}

function requireFile(files: InputTree["files"], file: string) {
  const bytes = files.get(file);
  if (!bytes) throw new Error(`Missing ${file}`);
  return bytes;
}

export function readSample({ inputSha256, files }: InputTree) {
  const manifest = manifestSchema.parse(
    JSON.parse(requireFile(files, "case.json").toString("utf8")),
  );
  const pages = manifest.pages.map((entry) =>
    typeof entry === "number" ? entry : entry.page,
  );
  validateFailures(manifest.referenceEngine.failures, pages, "referenceEngine");
  for (const [id, group] of Object.entries(manifest.groups)) {
    validateFailures(group.failures, pages, id);
    const file = `candidates/${id}/rebuilt.pptx`;
    if (!group.conversionFailure) requireFile(files, file);
    else if (files.has(file))
      throw new Error(`Conversion failure for ${id} conflicts with ${file}`);
  }
  return {
    inputSha256,
    files,
    source: requireFile(files, "source.pptx"),
    manifest,
    pages,
  };
}
