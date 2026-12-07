import { execFile } from "node:child_process";
import { readFile, readdir } from "node:fs/promises";
import { cpus, release, totalmem } from "node:os";
import { basename, join } from "node:path";
import { promisify } from "node:util";

import { collectWorkflow } from "../src/workflow.ts";
import { measure } from "./measure.ts";
import { fontDirectory } from "./project.ts";

const exec = promisify(execFile);

async function stdout(command: string, args: string[]): Promise<string> {
  return (await exec(command, args)).stdout.trim();
}

async function run(output: string): Promise<void> {
  const runtime = process.cwd();
  const skill = JSON.parse(
    await readFile(join(runtime, "collect/vendor/pptx.source.json"), "utf8"),
  ) as {
    commit: string;
  };
  const pptMaster = JSON.parse(
    await readFile(
      join(runtime, "collect/vendor/ppt-master.source.json"),
      "utf8",
    ),
  ) as {
    commit: string;
    version: string;
  };
  const resolved = JSON.parse(
    await readFile(join(runtime, "package-lock.json"), "utf8"),
  ) as {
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
  const operatingSystem = (await readFile("/etc/os-release", "utf8")).match(
    /^PRETTY_NAME="([^"]+)"/mu,
  )?.[1];
  if (!operatingSystem)
    throw new Error("Could not identify the Debian distribution");

  await stdout("python", ["vendor/ppt-master/scripts/attribution_guard.py"]);

  const sdkVersion = version("@officedk/pptxdk");
  const toolVersions = {
    "anthropic-pptx-skill": skill.commit,
    "ppt-master": pptMaster.version,
    pptxgenjs: version("pptxgenjs"),
    pptxdk: sdkVersion,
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
  await collectWorkflow(output, {
    environment: {
      cpu: cpus()[0]!.model,
      logicalCores: cpus().length,
      memoryBytes: totalmem(),
      os: operatingSystem,
      kernel: release(),
      toolVersions,
    },
    versions: {
      "anthropic-pptx-skill": skill.commit,
      "ppt-master": pptMaster.version,
      "pptxdk-cli": sdkVersion,
      "pptxdk-sdk": sdkVersion,
    },
    async sample(batch) {
      const { group, track, workload, mode } = batch;
      console.error(`Collecting ${track}/${workload} ${group} ${mode}`);
      return measure(batch);
    },
  });
}

const output = process.argv[2];
if (!output) throw new Error("Expected the workflow input output path");
await run(output);
