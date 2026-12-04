import { createHash } from "node:crypto";
import { mkdtemp, readFile, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { dirname, join, resolve } from "node:path";
import { parseArgs } from "node:util";

import { selectedPagesSchema, sizeSchema } from "@pptxbench/core";
import { EngineHost } from "@pptxbench/engine-host";
import { z } from "zod";

import { collectPresentation } from "../src/index.ts";
import { startLibreOffice } from "./presentation-docker.ts";
import { prepareSdk } from "./presentation-sdk.ts";

const text = z.string().min(1);
const sha256 = z.string().regex(/^[\da-f]{64}$/u);
const fileName = z.string().regex(/^[\da-z][\w.-]*$/iu);
const verifiedFile = z.strictObject({ path: text, sha256 });
const manifest = z.strictObject({
  name: text,
  source: verifiedFile,
  pages: selectedPagesSchema,
  size: sizeSchema,
  windowsVersions: z.strictObject({ os: text, powerpoint: text, wps: text }),
  libreofficeVersion: text,
  embedFonts: z.boolean(),
  fonts: z.array(verifiedFile.extend({ fileName, license: fileName })).min(1),
  licenses: z.record(fileName, verifiedFile),
});

const usage = [
  "Usage: presentation --benchmark <render-consistency|roundtrip-fidelity>",
  "       --case <collection-plan.json> --output <new-directory>",
  "       --pptxdk <built-package-directory|tarball.tgz> [--pptxdk-revision <commit>]",
  "       [--sdk-lock <package-lock.json>]",
  "       --libreoffice-image <collector-image> --engine-host <deployed-engine-host-directory>",
  "",
  "Set PPTX_ENGINE_HOST and optional PPTX_ENGINE_SSH_KEY for the Windows engine host.",
].join("\n");

async function run() {
  const { values } = parseArgs({
    options: {
      benchmark: { type: "string" },
      case: { type: "string" },
      output: { type: "string" },
      pptxdk: { type: "string" },
      "pptxdk-revision": { type: "string" },
      "sdk-lock": { type: "string" },
      "libreoffice-image": { type: "string" },
      "engine-host": { type: "string" },
      help: { type: "boolean" },
    },
  });
  if (values.help) {
    console.log(usage);
    return;
  }
  const benchmark = z
    .enum(["render-consistency", "roundtrip-fidelity"])
    .parse(values.benchmark);
  const {
    case: caseFile,
    output,
    pptxdk,
    "libreoffice-image": image,
    "engine-host": hostDir,
  } = values;
  if (!caseFile || !output || !pptxdk || !image || !hostDir)
    throw new Error(usage);

  const plan = manifest.parse(JSON.parse(await readFile(caseFile, "utf8")));
  const base = dirname(resolve(caseFile));
  async function readVerified(file: { path: string; sha256: string }) {
    const bytes = await readFile(resolve(base, file.path));
    if (createHash("sha256").update(bytes).digest("hex") !== file.sha256)
      throw new Error(`Input SHA-256 mismatch: ${file.path}`);
    return bytes;
  }
  const [pptx, fonts, licenses] = await Promise.all([
    readVerified(plan.source),
    Promise.all(
      plan.fonts.map(async (font) => ({
        ...font,
        bytes: await readVerified(font),
      })),
    ),
    Promise.all(
      Object.entries(plan.licenses).map(
        async ([name, file]) => [name, await readVerified(file)] as const,
      ),
    ),
  ]);

  const windows = new EngineHost();
  const staging = await mkdtemp(join(tmpdir(), "pptxbench-presentation-"));
  try {
    const sdkWork = join(staging, "sdk");
    const linuxWork = join(staging, "linux");
    const sdk = await prepareSdk(
      sdkWork,
      pptxdk,
      values["pptxdk-revision"],
      plan.embedFonts,
      values["sdk-lock"],
    );
    const libreoffice = await startLibreOffice(
      linuxWork,
      image,
      resolve(hostDir),
      plan.libreofficeVersion,
      fonts,
    );
    try {
      await collectPresentation(
        benchmark,
        output,
        {
          name: plan.name,
          pptx,
          pages: plan.pages,
          size: plan.size,
          windowsVersions: plan.windowsVersions,
          fonts: fonts.map(({ fileName, sha256, license }) => ({
            fileName,
            sha256,
            license,
          })),
          licenses: Object.fromEntries(licenses),
        },
        { windows, libreoffice, pptxdk: sdk },
      );
    } finally {
      await libreoffice.dispose();
    }
    console.log(`Collected ${benchmark} input: ${resolve(output)}`);
  } finally {
    windows.dispose();
    await rm(staging, { recursive: true, force: true });
  }
}

try {
  await run();
} catch (error) {
  console.error(error);
  process.exitCode = 1;
}
