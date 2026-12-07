import { execFile } from "node:child_process";
import { createHash } from "node:crypto";
import { mkdir, readFile, writeFile } from "node:fs/promises";
import { join } from "node:path";
import { promisify } from "node:util";

import { pageNumberSchema } from "@pptxbench/core";
import type { ExportSlidesRequest } from "@pptxbench/engine-host";
import { z } from "zod";

import type { PresentationHosts } from "../src/index.ts";

const exec = promisify(execFile);
const docker = (args: string[]) =>
  exec("docker", args, { maxBuffer: 4 * 1024 * 1024 }).then(({ stdout }) =>
    stdout.trim(),
  );
const exportedSlides = z.object({
  exportDescription: z.string().min(1),
  pages: z.array(pageNumberSchema),
});
const containerCase = "/tmp/pptxbench-case";
const containerFonts = `${containerCase}/fonts`;
const containerInput = "/tmp/pptxbench-source.pptx";
const containerOutput = "/tmp/pptxbench-output";
// The copied case directory is root-owned; PPT Master writes under /tmp directly.
const pptMasterCase = "/tmp/pptxbench-ppt-master";
const pptMasterScripts = "/opt/pptxbench/vendor/ppt-master/scripts";
const fontconfig = `<?xml version="1.0"?>
<!DOCTYPE fontconfig SYSTEM "urn:fontconfig:fonts.dtd">
<fontconfig>
  <dir>${containerFonts}</dir>
  <cachedir prefix="xdg">fontconfig</cachedir>
</fontconfig>
`;

type Font = { fileName: string; bytes: Uint8Array };

function failureSummary(error: unknown): string {
  const execution = error as Error & { stdout?: string; stderr?: string };
  const lines = [execution.stderr, execution.stdout, execution.message]
    .filter((value): value is string => Boolean(value))
    .flatMap((value) => value.split(/\r?\n/u))
    .map((line) => line.trim())
    .filter(Boolean);
  const line = lines.at(-1) ?? "unknown error";
  return line.length > 500 ? `${line.slice(0, 497)}...` : line;
}

/** Start one isolated collector container exposing the LibreOffice renderer,
 * resave host, and the vendored PPT Master roundtrip converter. The container
 * uses an isolated font set and the deployed engine-host CLI from the same
 * package build used outside Docker. Docker transfers files from the client. */
export async function startCollector(
  staging: string,
  image: string,
  engineHost: string,
  expectedVersion: string,
  fonts: readonly Font[],
): Promise<{
  libreoffice: PresentationHosts["libreoffice"];
  pptMaster: NonNullable<PresentationHosts["pptMaster"]>;
  dispose(): Promise<void>;
}> {
  const linuxCase = join(staging, "linux-case");
  const fontDir = join(linuxCase, "fonts");
  await mkdir(fontDir, { recursive: true });
  await writeFile(join(linuxCase, "fonts.conf"), fontconfig);
  for (const { fileName, bytes } of fonts)
    await writeFile(join(fontDir, fileName), bytes, { flag: "wx" });
  const source = JSON.parse(
    await readFile(
      new URL("../vendor/ppt-master.source.json", import.meta.url),
      "utf8",
    ),
  ) as { version: string };

  const container = await docker([
    "create",
    "--init",
    "--network=none",
    "--env",
    `FONTCONFIG_FILE=${containerCase}/fonts.conf`,
    image,
    "sleep",
    "infinity",
  ]);
  async function dispose() {
    await docker(["rm", "--force", container]);
  }
  const run = (...args: string[]) => docker(["exec", container, ...args]);

  try {
    await docker(["cp", linuxCase, `${container}:${containerCase}`]);
    await docker(["cp", engineHost, `${container}:/tmp/engine-host`]);
    await docker(["start", container]);

    const expectedPaths = fonts.map(
      ({ fileName }) => `${containerFonts}/${fileName}`,
    );
    const actualPaths = (await run("fc-list", "--format", "%{file}\\n")).split(
      "\n",
    );
    if (
      [...new Set(actualPaths)].sort().join("\n") !==
      expectedPaths.toSorted().join("\n")
    )
      throw new Error(
        "The LibreOffice font collection differs from the case font set",
      );
    for (const [index, { fileName, bytes }] of fonts.entries()) {
      const sha256 = createHash("sha256").update(bytes).digest("hex");
      const checksum = await run("sha256sum", expectedPaths[index]!);
      if (checksum.split(/\s/u, 1)[0] !== sha256)
        throw new Error(
          `LibreOffice container font SHA-256 mismatch: ${fileName}`,
        );
    }

    const banner = await run("soffice", "--version");
    const version = /^LibreOffice (\S+)/u.exec(banner)?.[1];
    if (version !== expectedVersion)
      throw new Error(
        `Expected LibreOffice ${expectedVersion}, received ${banner}`,
      );

    async function upload(pptx: Uint8Array) {
      const input = join(staging, "libreoffice-input.pptx");
      await writeFile(input, pptx);
      await docker(["cp", input, `${container}:${containerInput}`]);
    }

    const invoke = (command: "exportSlides" | "saveAs", ...args: string[]) =>
      run(
        "node",
        "/tmp/engine-host/dist/cli.js",
        command,
        "libreoffice",
        "--input",
        containerInput,
        ...args,
      );

    async function pptMasterScript(script: string, args: string[]) {
      try {
        return await run("python", `${pptMasterScripts}/${script}`, ...args);
      } catch (error) {
        throw new Error(
          `PPT Master ${script} failed: ${failureSummary(error)}`,
        );
      }
    }

    const libreoffice = {
      version,
      async exportSlides({ pptx, width, height, pages }: ExportSlidesRequest) {
        await upload(pptx);
        const stdout = await invoke(
          "exportSlides",
          "--output",
          containerOutput,
          "--width",
          String(width),
          "--height",
          String(height),
          ...(pages === undefined ? [] : ["--pages", pages.join(",")]),
        );
        const result = exportedSlides.parse(JSON.parse(stdout));
        const localOutput = join(staging, "libreoffice-renders");
        await docker(["cp", `${container}:${containerOutput}`, localOutput]);
        const slides = await Promise.all(
          result.pages.map(async (page) => ({
            page,
            png: await readFile(join(localOutput, `${page}.png`)),
          })),
        );
        return { slides, exportDescription: result.exportDescription };
      },
      async saveAs(pptx: Uint8Array) {
        await upload(pptx);
        const containerRebuilt = `${containerOutput}.pptx`;
        await invoke("saveAs", "--output", containerRebuilt);
        const localOutput = join(staging, "libreoffice-rebuilt.pptx");
        await docker(["cp", `${container}:${containerRebuilt}`, localOutput]);
        return readFile(localOutput);
      },
    };

    const pptMaster = {
      version: source.version,
      async rebuild(pptx: Uint8Array) {
        const work = `${pptMasterCase}/work`;
        const localSource = join(staging, "ppt-master-source.pptx");
        const localRebuilt = join(staging, "ppt-master-rebuilt.pptx");
        await writeFile(localSource, pptx);
        await run("rm", "-rf", work);
        await run("mkdir", "-p", work);
        await docker(["cp", localSource, `${container}:${work}/source.pptx`]);
        await pptMasterScript("pptx_to_svg.py", [
          `${work}/source.pptx`,
          "-o",
          `${work}/project`,
        ]);
        const copies = (
          await run("find", `${work}/project`, "-type", "f", "-name", "*.pptx")
        ).trim();
        if (copies)
          throw new Error(
            `PPT Master retained source copies: ${copies.split("\n").slice(0, 3).join(", ")}`,
          );
        await pptMasterScript("svg_to_pptx.py", [
          `${work}/project`,
          "-s",
          "svg-flat",
          "--native-charts-and-tables",
          "-o",
          `${work}/rebuilt.pptx`,
        ]);
        const written = await run("test", "-s", `${work}/rebuilt.pptx`).then(
          () => true,
          () => false,
        );
        if (!written)
          throw new Error("PPT Master did not write a rebuilt presentation");
        await docker(["cp", `${container}:${work}/rebuilt.pptx`, localRebuilt]);
        const rebuilt = await readFile(localRebuilt);
        if (!rebuilt.length)
          throw new Error("PPT Master produced an empty presentation");
        return { pptx: rebuilt };
      },
    };

    return { libreoffice, pptMaster, dispose };
  } catch (error) {
    await dispose();
    throw error;
  }
}
