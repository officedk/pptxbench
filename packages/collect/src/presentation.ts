import { createHash } from "node:crypto";
import { existsSync } from "node:fs";
import { mkdir, mkdtemp, rename, rm, writeFile } from "node:fs/promises";
import { dirname, join, resolve } from "node:path";

import {
  groupKeySchema,
  inspectPng,
  selectedPagesSchema,
  sizeSchema,
} from "@pptxbench/core";
import type {
  EngineHost,
  ExportSlidesRequest,
  RequiredFont,
  SlideExport,
} from "@pptxbench/engine-host";
import type { z } from "zod";

export type PresentationCase = {
  name: string;
  pptx: Uint8Array;
  pages: z.input<typeof selectedPagesSchema>;
  size: z.input<typeof sizeSchema>;
  windowsVersions: { os: string; powerpoint: string; wps: string };
  fonts: readonly (RequiredFont & { license: string })[];
  licenses: Readonly<Record<string, Uint8Array>>;
};

type RenderHost = {
  version: string;
  environment: Record<string, string>;
  exportSlides(
    request: ExportSlidesRequest,
  ): Promise<SlideExport & { diagnostics?: unknown }>;
};

export type PresentationHosts = {
  windows: Pick<
    EngineHost,
    "preflight" | "exportSlides" | "open" | "saveAs" | "close"
  >;
  libreoffice: RenderHost & {
    saveAs(source: Uint8Array): Promise<Uint8Array>;
  };
  pptxdk: RenderHost & {
    rebuild(
      source: Uint8Array,
    ): Promise<{ pptx: Uint8Array; diagnostics?: unknown }>;
  };
};

export type PresentationBenchmark = "render-consistency" | "roundtrip-fidelity";

const names = {
  powerpoint: "PowerPoint",
  wps: "WPS Presentation",
  libreoffice: "LibreOffice Impress",
  pptxdk: "pptxdk",
};

const windowsEngines = ["powerpoint", "wps"] as const;

type Group = { name: string; version: string; note: string };
type CaptureRequest = ExportSlidesRequest & { pages: readonly number[] };
type WindowsVersion = Pick<
  PresentationCase["windowsVersions"],
  "powerpoint" | "wps"
>;

async function writeJson(file: string, value: unknown) {
  await writeFile(file, JSON.stringify(value, null, 2) + "\n");
}

async function writeCaptures(
  staging: string,
  id: string,
  request: CaptureRequest,
  { slides, exportDescription }: SlideExport,
) {
  const directory = join(staging, "renders", id);
  const expected = new Set(request.pages);
  await mkdir(directory, { recursive: true });
  for (const { page, png } of slides) {
    if (!expected.delete(page))
      throw new Error(
        `${id} exported an unexpected or duplicate slide ${page}`,
      );
    const { width, height } = await inspectPng(Buffer.from(png));
    if (width !== request.width || height !== request.height)
      throw new Error(`${id} exported slide ${page} at ${width} × ${height}`);
    await writeFile(join(directory, `${page}.png`), png);
  }
  if (expected.size)
    throw new Error(`${id} did not export slides ${[...expected].join(", ")}`);
  if (!exportDescription.trim())
    throw new Error(`${id} did not report its export method`);
  return exportDescription;
}

async function collectRenders(
  staging: string,
  request: CaptureRequest,
  { windows, libreoffice, pptxdk }: PresentationHosts,
  versions: WindowsVersion,
) {
  const groups: Record<string, Group> = {};
  for (const engine of windowsEngines) {
    const exported = await windows.exportSlides(engine, request);
    groups[engine] = {
      name: names[engine],
      version: versions[engine],
      note: await writeCaptures(staging, engine, request, exported),
    };
  }
  const officeExport = await libreoffice.exportSlides(request);
  groups.libreoffice = {
    name: names.libreoffice,
    version: libreoffice.version,
    note: await writeCaptures(staging, "libreoffice", request, officeExport),
  };
  const sdkExport = await pptxdk.exportSlides(request);
  groups.pptxdk = {
    name: names.pptxdk,
    version: pptxdk.version,
    note: await writeCaptures(staging, "pptxdk", request, sdkExport),
  };
  return { groups, diagnostics: sdkExport.diagnostics };
}

async function resaveInWps(
  windows: PresentationHosts["windows"],
  pptx: Uint8Array,
) {
  const { sessionId } = await windows.open("wps", { pptx, visible: false });
  try {
    return await windows.saveAs("wps", sessionId);
  } finally {
    await windows.close("wps", sessionId);
  }
}

async function collectRoundtrip(
  staging: string,
  request: CaptureRequest,
  { windows, libreoffice, pptxdk }: PresentationHosts,
  versions: WindowsVersion,
) {
  const original = await windows.exportSlides("powerpoint", request);
  const referenceEngine: Group = {
    name: names.powerpoint,
    version: versions.powerpoint,
    note: await writeCaptures(staging, "source", request, original),
  };
  const groups: Record<string, Group> = {
    pptxdk: {
      name: names.pptxdk,
      version: pptxdk.version,
      note: "Import PPTX, generate React TSX, and build PPTX with pptxdk",
    },
    libreoffice: {
      name: names.libreoffice,
      version: libreoffice.version,
      note: "Open and resave as PPTX in headless LibreOffice Impress",
    },
    wps: {
      name: names.wps,
      version: versions.wps,
      note: "Open and save a PPTX copy in WPS Presentation",
    },
  };

  async function collectCandidate(id: keyof typeof groups, pptx: Uint8Array) {
    if (!pptx.length) throw new Error(`${id} produced an empty presentation`);
    const directory = join(staging, "candidates", id);
    await mkdir(directory, { recursive: true });
    await writeFile(join(directory, "rebuilt.pptx"), pptx);
    const candidate = { ...request, pptx };
    const exported = await windows.exportSlides("powerpoint", candidate);
    await writeCaptures(staging, id, candidate, exported);
  }

  const built = await pptxdk.rebuild(request.pptx);
  await collectCandidate("pptxdk", built.pptx);
  await collectCandidate("libreoffice", await libreoffice.saveAs(request.pptx));
  await collectCandidate("wps", await resaveInWps(windows, request.pptx));
  return { groups, referenceEngine, diagnostics: built.diagnostics };
}

/** Collect one sample in the offline scorer's input format. Desktop font
 * preflight must pass before the source is sent to any rendering host. */
export async function collectPresentation(
  benchmark: PresentationBenchmark,
  outputDirectory: string,
  sample: PresentationCase,
  hosts: PresentationHosts,
): Promise<void> {
  const destination = resolve(outputDirectory);
  if (existsSync(destination))
    throw new Error(`Output already exists: ${destination}`);

  const pages = selectedPagesSchema.parse(sample.pages);
  const size = sizeSchema.parse(sample.size);
  if (!sample.name.trim() || !sample.pptx.length)
    throw new Error("Expected a sample name and a nonempty presentation");

  if (!sample.fonts.length)
    throw new Error("Expected at least one verified font");
  for (const [name, bytes] of Object.entries(sample.licenses)) {
    groupKeySchema.parse(name);
    if (!bytes.length) throw new Error(`Empty font license: ${name}`);
  }
  const fonts = sample.fonts.map(({ fileName, sha256, license }) => {
    groupKeySchema.parse(fileName);
    if (
      !/^[\da-f]{64}$/iu.test(sha256) ||
      !Object.hasOwn(sample.licenses, license)
    )
      throw new Error(
        `Expected a SHA-256 digest and a license for ${fileName}`,
      );
    return { fileName, sha256 };
  });
  if (
    new Set(fonts.map(({ fileName }) => fileName.toLowerCase())).size !==
    fonts.length
  )
    throw new Error("Duplicate required font file name");

  const { windows, libreoffice, pptxdk } = hosts;
  const preflight = {} as Record<
    (typeof windowsEngines)[number],
    Awaited<ReturnType<EngineHost["preflight"]>>
  >;
  for (const engine of windowsEngines) {
    preflight[engine] = await windows.preflight(engine, {
      osVersion: sample.windowsVersions.os,
      version: sample.windowsVersions[engine],
      fonts,
    });
  }
  const metadata = {
    sourceSha256: createHash("sha256").update(sample.pptx).digest("hex"),
    fonts: sample.fonts,
    environments: {
      windows: preflight,
      libreoffice: libreoffice.environment,
      pptxdk: pptxdk.environment,
    },
  };
  const manifest = { case: sample.name, pages, size };
  const request = {
    ...size,
    pages: pages.map((entry) =>
      typeof entry === "number" ? entry : entry.page,
    ),
    pptx: sample.pptx,
  };
  const parent = dirname(destination);
  await mkdir(parent, { recursive: true });
  const staging = await mkdtemp(join(parent, ".pptxbench-collect-"));
  try {
    await writeFile(join(staging, "source.pptx"), sample.pptx);
    const licenses = join(staging, "licenses");
    await mkdir(licenses);
    for (const [name, bytes] of Object.entries(sample.licenses))
      await writeFile(join(licenses, name), bytes);

    const versions = {
      powerpoint: preflight.powerpoint.version,
      wps: preflight.wps.version,
    };
    const { diagnostics, ...result } =
      benchmark === "render-consistency"
        ? await collectRenders(staging, request, hosts, versions)
        : await collectRoundtrip(staging, request, hosts, versions);
    await writeJson(join(staging, "collection.json"), {
      ...metadata,
      pptxdkDiagnostics: diagnostics,
    });
    await writeJson(join(staging, "case.json"), { ...manifest, ...result });
    await rename(staging, destination);
  } finally {
    await rm(staging, { recursive: true, force: true });
  }
}
