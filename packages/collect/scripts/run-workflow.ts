import { execFile } from "node:child_process";
import { createHash } from "node:crypto";
import { copyFile, readFile, readdir, writeFile } from "node:fs/promises";
import { cpus, release, totalmem } from "node:os";
import { basename, join } from "node:path";
import { promisify } from "node:util";

import { collectWorkflow } from "../src/workflow.ts";
import { measure, rssIntervalMs } from "./measure.ts";
import { createProject, fontDirectory, image } from "./project.ts";

const exec = promisify(execFile);

async function stdout(command: string, args: string[]): Promise<string> {
  return (await exec(command, args)).stdout.trim();
}

function required(name: string): string {
  const value = process.env[name];
  if (!value) throw new Error(`Missing ${name}`);
  return value;
}

async function run(output: string): Promise<void> {
  const runtime = process.cwd();
  const skill = JSON.parse(
    await readFile(join(runtime, "collect/vendor/pptx.source.json"), "utf8"),
  ) as {
    commit: string;
    archiveSha256: string;
  };
  const runtimeLock = await readFile(join(runtime, "package-lock.json"));
  const resolved = JSON.parse(runtimeLock.toString()) as {
    packages: Record<string, { version: string }>;
  };
  function version(name: string): string {
    const entry = resolved.packages[`node_modules/${name}`];
    if (!entry) throw new Error(`Missing installed dependency ${name}`);
    return entry.version;
  }

  const allowedFonts = (await readdir(fontDirectory))
    .filter((file) => file.endsWith(".ttf"))
    .sort();
  const visibleFonts = [
    ...new Set(
      (await stdout("fc-list", ["--format", "%{file}\n"])).split("\n"),
    ),
  ].sort();
  if (
    allowedFonts.length === 0 ||
    JSON.stringify(visibleFonts.map((file) => basename(file))) !==
      JSON.stringify(allowedFonts) ||
    visibleFonts.some((file) => !file.startsWith(`${runtime}/fonts/`))
  ) {
    throw new Error(`Unexpected visible fonts: ${visibleFonts.join(", ")}`);
  }
  const fonts: Record<string, string> = {};
  for (const font of allowedFonts) {
    fonts[font] = createHash("sha256")
      .update(await readFile(new URL(font, fontDirectory)))
      .digest("hex");
  }
  const operatingSystem = (await readFile("/etc/os-release", "utf8")).match(
    /^PRETTY_NAME="([^"]+)"/mu,
  )?.[1];
  if (!operatingSystem)
    throw new Error("Could not identify the Debian distribution");

  const sdkVersion = version("@officedk/pptxdk");
  const artifactSha256 = required("PPTXBENCH_PPTXDK_SHA256");
  const validationSha256 = required("PPTXBENCH_VALIDATION_SHA256");
  const sdkRevision = process.env.PPTXBENCH_PPTXDK_REVISION;
  const toolVersions = {
    "anthropic-pptx-skill": skill.commit,
    pptxgenjs: version("pptxgenjs"),
    pptxdk: sdkVersion,
    ...(sdkRevision ? { "pptxdk-revision": sdkRevision } : {}),
    "pptxdk-sha256": artifactSha256,
    "pptxdk-validation": version("@pptxdk/validation"),
    "pptxdk-validation-sha256": validationSha256,
    "python-pptx": await stdout("python", [
      "-c",
      "import pptx; print(pptx.__version__)",
    ]),
    python: await stdout("python", ["--version"]),
    node: process.versions.node,
    npm: await stdout("npm", ["--version"]),
    libreoffice: await stdout("soffice", ["--version"]),
    poppler: await stdout("dpkg-query", [
      "-W",
      "-f=${Version}",
      "poppler-utils",
    ]),
    fontconfig: await stdout("dpkg-query", [
      "-W",
      "-f=${Version}",
      "fontconfig",
    ]),
  };
  const workloadSources: Record<string, ReturnType<typeof createProject>> = {};
  await collectWorkflow(output, {
    environment: {
      cpu: cpus()[0]!.model,
      logicalCores: cpus().length,
      memoryBytes: totalmem(),
      os: operatingSystem,
      kernel: release(),
      containerImageDigest: required("PPTXBENCH_BASE_IMAGE_DIGEST"),
      toolVersions,
    },
    versions: {
      "anthropic-pptx-skill": skill.commit,
      "pptxdk-cli": sdkVersion,
      "pptxdk-sdk": sdkVersion,
    },
    async sample(batch) {
      const { group, track, workload, mode } = batch;
      console.error(`Collecting ${track}/${workload} ${group} ${mode}`);
      workloadSources[`${track}/${workload}`] ??= createProject(batch);
      return measure(batch);
    },
  });

  const protocol = {
    collectorImage: required("PPTXBENCH_COLLECTOR_IMAGE_ID"),
    skill,
    fonts,
    rssIntervalMs,
    rss: "Sampled sum of VmRSS for the live worker and its descendants. Peaks between observations can be missed.",
    cold: "One fresh worker per round, timed from launch to inspection completion. The operating-system page cache is shared.",
    warm: "One persistent SDK worker per track and workload. A fresh document is resolved once per round.",
    phases: {
      generate:
        "Create or revise the full presentation and write PPTX, including the upstream theme patch when applicable.",
      validate:
        "Run the skill validator or the independent pptxdk validation package on the written PPTX.",
      render:
        "Write the PNGs at 150 DPI. The skill converts the full PPTX to PDF before cutting the requested pages.",
      inspect:
        "Verify text, table contents, native chart data, and picture descriptions from all slides for creation. Read the fresh target PNG and verify its page and dimensions for revision.",
    },
    artifactChecks:
      "Verify the PPTX slide count and EMU dimensions after each timed run. Verify PNG dimensions from IHDR after creation and during revision inspection.",
  };
  await writeFile(
    join(output, "collection.json"),
    JSON.stringify(protocol, null, 2) + "\n",
  );
  await writeFile(
    join(output, "projects.json"),
    JSON.stringify(workloadSources, null, 2) + "\n",
  );
  await writeFile(join(output, "runtime-lock.json"), runtimeLock);
  await copyFile(image, join(output, "relay-network.png"));
}

const output = process.argv[2];
if (!output) throw new Error("Expected the workflow input output path");
await run(output);
