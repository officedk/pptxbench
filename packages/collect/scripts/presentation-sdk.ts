import { execFile } from "node:child_process";
import { createHash } from "node:crypto";
import { copyFile, mkdir, readFile, writeFile } from "node:fs/promises";
import { createRequire } from "node:module";
import { arch, platform, release } from "node:os";
import { join, resolve, sep } from "node:path";
import { pathToFileURL } from "node:url";
import { promisify } from "node:util";

import { pageNumberSchema } from "@pptxbench/core";
import sharp from "sharp";
import { z } from "zod";

import type { PresentationHosts } from "../src/index.ts";
import { putArtifact } from "./local-artifact.ts";

const exec = promisify(execFile);
const packageManifest = z.object({
  name: z.literal("@officedk/pptxdk"),
  version: z.string().min(1),
  bin: z.object({ pptxdk: z.string().min(1) }),
});
const codegenerated = z.object({
  kind: z.literal("data"),
  variant: z.literal("generated"),
  data: z.object({
    entry: z.string().min(1),
    diagnostics: z.array(z.unknown()),
  }),
});

type SdkResolution = {
  report: { dimensions: { width: number; height: number } };
};

type SdkNode = {
  importPptxFile(path: string): Promise<{
    document: unknown;
    report: { diagnostics: readonly unknown[] };
  }>;
  resolve(
    document: unknown,
    options: { useSystemFonts: false },
  ): Promise<SdkResolution>;
  paintPng(
    resolution: SdkResolution,
    options: { dpi: number; pages?: readonly number[] },
  ): Promise<{
    pages: readonly {
      page: number;
      png?: Uint8Array;
      errors: readonly unknown[];
      placeholders: readonly unknown[];
    }[];
  }>;
};

/** Install the local SDK as a normal consumer. Generated user source resolves
 * the same package and dependencies as the direct Node preview. */
export async function prepareSdk(
  staging: string,
  artifact: string,
  revision: string | undefined,
  embedFonts: boolean,
  runtimeLock?: string,
): Promise<PresentationHosts["pptxdk"]> {
  await mkdir(staging);
  const stagedArtifact = join(staging, "pptxdk.tgz");
  const artifactSha256 = await putArtifact(artifact, stagedArtifact);
  await writeFile(
    join(staging, "package.json"),
    JSON.stringify({
      name: "pptxbench-presentation-sdk",
      private: true,
      type: "module",
      dependencies: { "@officedk/pptxdk": "file:pptxdk.tgz" },
    }) + "\n",
  );
  if (runtimeLock)
    await copyFile(resolve(runtimeLock), join(staging, "package-lock.json"));
  await exec(
    "npm",
    [
      runtimeLock ? "ci" : "install",
      "--omit=dev",
      "--no-audit",
      "--no-fund",
      "--prefer-offline",
    ],
    { cwd: staging },
  );
  const lock = await readFile(join(staging, "package-lock.json"));
  const packageDir = join(staging, "node_modules", "@officedk", "pptxdk");
  const { version, bin } = packageManifest.parse(
    JSON.parse(await readFile(join(packageDir, "package.json"), "utf8")),
  );
  const require = createRequire(join(staging, "package.json"));
  const nodeEntry = require.resolve("@officedk/pptxdk/node");
  const sdk = (await import(pathToFileURL(nodeEntry).href)) as SdkNode;
  const cli = resolve(packageDir, bin.pptxdk);
  const source = join(staging, "sdk-source.pptx");

  return {
    version,
    environment: {
      artifactSha256,
      ...(revision ? { revision } : {}),
      runtimeLockSha256: createHash("sha256").update(lock).digest("hex"),
      nodeVersion: process.versions.node,
      platform: platform(),
      kernel: release(),
      architecture: arch(),
    },
    async exportSlides({ pptx, width, height, pages }) {
      await writeFile(source, pptx);
      const imported = await sdk.importPptxFile(source);
      const resolution = await sdk.resolve(imported.document, {
        useSystemFonts: false,
      });
      const dimensions = resolution.report.dimensions;
      // SDK DPI is uniform. Render at enough resolution for both axes before
      // fitting any pixels that remain off the requested canvas.
      const dpi = Math.max(
        (96 * width) / dimensions.width,
        (96 * height) / dimensions.height,
      );
      const preview = await sdk.paintPng(resolution, {
        dpi,
        ...(pages === undefined ? {} : { pages }),
      });
      const placeholders = preview.pages.flatMap(({ page, placeholders }) =>
        placeholders.map((placeholder) => ({ page, placeholder })),
      );
      const slides = [];
      let resized = false;
      for (const { page, png, errors } of preview.pages) {
        if (!png || errors.length) {
          throw new Error(
            `pptxdk preview failed for slide ${page}: ${JSON.stringify(errors)}`,
          );
        }
        const frame = sharp(png);
        const pixels = await frame.metadata();
        const needsResize = pixels.width !== width || pixels.height !== height;
        slides.push({
          page: pageNumberSchema.parse(page),
          png: needsResize
            ? await frame
                .resize(width, height, { fit: "fill" })
                .png()
                .toBuffer()
            : png,
        });
        resized ||= needsResize;
      }
      return {
        slides,
        exportDescription: `pptxdk PPTX import and native PNG preview at ${dpi} DPI${resized ? `, resized to ${width} × ${height} pixels with Sharp` : ""}`,
        diagnostics: { import: imported.report.diagnostics, placeholders },
      };
    },
    async rebuild(pptx) {
      await writeFile(source, pptx);
      const generated = join(staging, "react");
      const args = [
        "codegen",
        source,
        "--target",
        "react",
        "--runtime",
        "node",
        "--out-dir",
        generated,
        "--output",
        "structured",
      ];
      const { stdout } = await exec(process.execPath, [cli, ...args], {
        cwd: staging,
        maxBuffer: 8 * 1024 * 1024,
      });
      const { data } = codegenerated.parse(JSON.parse(stdout));
      const entry = resolve(generated, data.entry);
      if (!entry.startsWith(generated + sep))
        throw new Error(
          "pptxdk codegen reported an entry outside the generated project",
        );
      const rebuilt = join(staging, "sdk-rebuilt.pptx");
      await exec(
        process.execPath,
        [
          cli,
          "build",
          entry,
          "--out",
          rebuilt,
          ...(embedFonts ? ["--embed-fonts", "full"] : []),
        ],
        { cwd: staging, maxBuffer: 8 * 1024 * 1024 },
      );
      return { pptx: await readFile(rebuilt), diagnostics: data.diagnostics };
    },
  };
}
