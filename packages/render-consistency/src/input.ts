import {
  decodePng,
  groupKeySchema,
  pageNumberSchema,
  readInputTree,
  selectedPagesSchema,
  sizeSchema,
  type CapabilityTag,
  type Capture,
  type InputTree,
} from "@pptxbench/core";
import { z } from "zod";

const text = z.string().min(1);

export const manifestSchema = z.strictObject({
  case: text,
  pages: selectedPagesSchema,
  size: sizeSchema,
  groups: z
    .record(
      groupKeySchema,
      z.strictObject({
        name: text,
        version: text,
        label: text.optional(),
        note: text.optional(),
        failures: z
          .array(z.strictObject({ page: pageNumberSchema, reason: text }))
          .optional(),
      }),
    )
    .refine(
      (groups) => Object.keys(groups).length >= 2,
      "Expected at least two groups",
    ),
});

export type GroupLabel = {
  id: string;
  name: string;
  version: string;
  label?: string | undefined;
  note?: string | undefined;
};
export type InputGroup = GroupLabel & { images: Map<number, Capture> };
export type Input = {
  sample: string;
  digest: string;
  pages: number[];
  pageTags: Record<number, CapabilityTag[]>;
  size: { width: number; height: number };
  groups: InputGroup[];
};

export function retainInputFile(name: string): boolean {
  return (
    name === "source.pptx" ||
    name === "case.json" ||
    (name.startsWith("renders/") && name.endsWith(".png"))
  );
}

/** Read every file once. The digest and the decoded captures refer to the same bytes. */
export async function readInput(root: string): Promise<Input> {
  return parseInputTree(await readInputTree(root, retainInputFile));
}

export async function parseInputTree({
  files,
  inputSha256,
}: InputTree): Promise<Input> {
  if (!files.get("source.pptx")?.length)
    throw new Error("Expected a nonempty source.pptx");
  const manifestBytes = files.get("case.json");
  if (!manifestBytes) throw new Error("Missing case.json");
  const manifest = manifestSchema.parse(
    JSON.parse(manifestBytes.toString("utf8")),
  );
  const pages = manifest.pages.map((entry) =>
    typeof entry === "number" ? entry : entry.page,
  );
  const pageTags = Object.fromEntries(
    manifest.pages.flatMap((entry) =>
      typeof entry === "number" || entry.tags === undefined
        ? []
        : [[entry.page, entry.tags]],
    ),
  );
  const groups: InputGroup[] = [];
  for (const [id, group] of Object.entries(manifest.groups)) {
    const images = new Map<number, Capture>();
    const failures = new Map(
      group.failures?.map((failure) => [failure.page, failure.reason]),
    );
    for (const page of pages) {
      const png = files.get(`renders/${id}/${page}.png`);
      const reason = failures.get(page);
      images.set(
        page,
        png
          ? await decodePng(png, manifest.size)
          : reason
            ? { status: "missing", reason }
            : { status: "missing" },
      );
    }
    groups.push({
      id,
      name: group.name,
      version: group.version,
      label: group.label,
      note: group.note,
      images,
    });
  }
  return {
    sample: manifest.case,
    pages,
    pageTags,
    size: manifest.size,
    groups,
    digest: inputSha256,
  };
}
