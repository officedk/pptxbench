import { mkdtemp, readFile, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { dirname, join, resolve } from "node:path";
import { parseArgs } from "node:util";

import { selectedPagesSchema, sizeSchema } from "@pptxbench/core";
import { EngineHost } from "@pptxbench/engine-host";
import { z } from "zod";

import { collectPresentation } from "../src/index.ts";
import { resolveArtifact } from "./local-artifact.ts";
import { startCollector } from "./presentation-docker.ts";
import { prepareSdk } from "./presentation-sdk.ts";

const text = z.string().min(1);
const fileName = z.string().regex(/^[\da-z][\w.-]*$/iu);
const inputFile = z.strictObject({ path: text });
const manifest = z.strictObject({
  name: text,
  source: inputFile,
  pages: selectedPagesSchema,
  size: sizeSchema,
  windowsVersions: z.strictObject({ os: text, powerpoint: text, wps: text }),
  libreofficeVersion: text,
  embedFonts: z.boolean(),
  fonts: z.array(inputFile.extend({ fileName, license: fileName })).min(1),
  licenses: z.record(fileName, inputFile),
});

const usage = [
  "Usage: presentation --benchmark <render-consistency|roundtrip-fidelity>",
  "       --case <collection-plan.json> --output <new-directory>",
  "       --pptxdk <tarball.tgz>",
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

  const artifact = await resolveArtifact(pptxdk);
  const plan = manifest.parse(JSON.parse(await readFile(caseFile, "utf8")));
  const base = dirname(resolve(caseFile));
  const readInput = ({ path }: { path: string }) =>
    readFile(resolve(base, path));
  const [pptx, fonts, licenses] = await Promise.all([
    readInput(plan.source),
    Promise.all(
      plan.fonts.map(async (font) => ({
        fileName: font.fileName,
        license: font.license,
        bytes: await readInput(font),
      })),
    ),
    Promise.all(
      Object.entries(plan.licenses).map(
        async ([name, file]) => [name, await readInput(file)] as const,
      ),
    ),
  ]);

  const windows = new EngineHost();
  const staging = await mkdtemp(join(tmpdir(), "pptxbench-presentation-"));
  try {
    const sdkWork = join(staging, "sdk");
    const linuxWork = join(staging, "linux");
    const sdk = await prepareSdk(sdkWork, artifact, plan.embedFonts);
    const collector = await startCollector(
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
          fonts,
          licenses: Object.fromEntries(licenses),
        },
        {
          windows,
          libreoffice: collector.libreoffice,
          pptxdk: sdk,
          pptMaster: collector.pptMaster,
        },
      );
    } finally {
      await collector.dispose();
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
