import { createHash } from "node:crypto";
import { readdir, readFile } from "node:fs/promises";
import path from "node:path";

import { createCanvas, loadImage } from "@napi-rs/canvas";
import { z } from "zod";

import { inspectPng } from "./png.ts";

const text = z.string().min(1);
const positive = z.number().int().positive();
const groupKey = text.refine(
  (key) => !/[\\/\0]/u.test(key) && ![".", "..", "__proto__"].includes(key),
  "Invalid group directory",
);

export const manifestSchema = z.strictObject({
  case: text,
  pages: z
    .array(positive)
    .min(1)
    .refine(
      (pages) => new Set(pages).size === pages.length,
      "Duplicate slide number",
    ),
  size: z.strictObject({ width: positive, height: positive }),
  renderers: z
    .record(
      groupKey,
      z.strictObject({
        name: text,
        version: text,
        capture: text,
        label: text.optional(),
        note: text.optional(),
        failures: z
          .array(z.strictObject({ page: positive, reason: text }))
          .optional(),
      }),
    )
    .refine(
      (groups) => Object.keys(groups).length >= 2,
      "Expected at least two groups",
    ),
});

export type ImageIssue =
  | { status: "missing"; reason?: string }
  | { status: "invalid-png" }
  | { status: "size-mismatch"; actual: { width: number; height: number } };

export type Capture = ImageIssue | { status: "ok"; png: Buffer; rgb: Buffer };
export type GroupLabel = {
  id: string;
  name: string;
  version: string;
  label?: string | undefined;
  note?: string | undefined;
  capture: string;
};
export type InputGroup = GroupLabel & { images: Map<number, Capture> };
export type Input = {
  sample: string;
  digest: string;
  pages: number[];
  size: { width: number; height: number };
  groups: InputGroup[];
};

async function listFiles(root: string, prefix = ""): Promise<string[]> {
  const names: string[] = [];
  for (const item of await readdir(path.join(root, prefix), {
    withFileTypes: true,
  })) {
    const name = path.posix.join(prefix, item.name);
    if (item.isFile()) names.push(name);
    else if (item.isDirectory()) names.push(...(await listFiles(root, name)));
    else throw new Error("Expected a regular file or directory: " + name);
  }
  return names;
}

async function decode(png: Buffer, size: Input["size"]): Promise<Capture> {
  try {
    const meta = await inspectPng(png);
    if (meta.width !== size.width || meta.height !== size.height)
      return {
        status: "size-mismatch",
        actual: { width: meta.width, height: meta.height },
      };
    // Skia interprets embedded ICC profiles and PNG gamma/chromaticities when
    // painting into the sRGB canvas. Keep the submitted PNG intact for inspection.
    const canvas = createCanvas(size.width, size.height);
    const context = canvas.getContext("2d", { colorSpace: "srgb" });
    context.fillStyle = "white";
    context.fillRect(0, 0, size.width, size.height);
    context.drawImage(await loadImage(png), 0, 0);
    const rgba = context.getImageData(0, 0, size.width, size.height).data;
    const rgb = Buffer.allocUnsafe(size.width * size.height * 3);
    for (let source = 0, target = 0; source < rgba.length; source += 4) {
      rgb[target++] = rgba[source]!;
      rgb[target++] = rgba[source + 1]!;
      rgb[target++] = rgba[source + 2]!;
    }
    return { status: "ok", png, rgb };
  } catch {
    return { status: "invalid-png" };
  }
}

/** Read every file once. The digest and the decoded captures refer to the same bytes. */
export async function readInput(root: string): Promise<Input> {
  const files = (await listFiles(root))
    .map((name) => Buffer.from(name))
    .sort((left, right) => left.compare(right));
  const hash = createHash("sha256");
  const captures = new Map<string, Buffer>();
  let manifestBytes: Buffer | undefined;
  let hasSource = false;
  const length = Buffer.alloc(8);
  for (const nameBytes of files) {
    const name = nameBytes.toString();
    const bytes = await readFile(path.join(root, name));
    for (const field of [nameBytes, bytes]) {
      length.writeBigUInt64BE(BigInt(field.length));
      hash.update(length).update(field);
    }
    if (name === "source.pptx") hasSource = bytes.length > 0;
    else if (name === "case.json") manifestBytes = bytes;
    else if (name.startsWith("renders/") && name.endsWith(".png"))
      captures.set(name, bytes);
  }
  if (!hasSource) throw new Error("Expected a nonempty source.pptx");
  if (!manifestBytes) throw new Error("Missing case.json");
  const manifest = manifestSchema.parse(
    JSON.parse(manifestBytes.toString("utf8")),
  );
  const groups: InputGroup[] = [];
  for (const [id, group] of Object.entries(manifest.renderers)) {
    const images = new Map<number, Capture>();
    const failures = new Map(
      group.failures?.map((failure) => [failure.page, failure.reason]),
    );
    for (const page of manifest.pages) {
      const png = captures.get(`renders/${id}/${page}.png`);
      const reason = failures.get(page);
      images.set(
        page,
        png
          ? await decode(png, manifest.size)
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
      capture: group.capture,
      note: group.note,
      images,
    });
  }
  return {
    sample: manifest.case,
    pages: manifest.pages,
    size: manifest.size,
    groups,
    digest: hash.digest("hex"),
  };
}
