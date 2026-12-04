import { execFile } from "node:child_process";
import { mkdir, readFile, writeFile } from "node:fs/promises";
import { join } from "node:path";
import { promisify } from "node:util";

import { pageNumberSchema } from "@pptxbench/core";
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
const fontconfig = `<?xml version="1.0"?>
<!DOCTYPE fontconfig SYSTEM "urn:fontconfig:fonts.dtd">
<fontconfig>
  <dir>${containerFonts}</dir>
  <cachedir prefix="xdg">fontconfig</cachedir>
</fontconfig>
`;

type Font = { fileName: string; sha256: string; bytes: Uint8Array };

/** Use an isolated font set and the deployed engine-host CLI from the same
 * package build used outside Docker. Docker transfers files from the client. */
export async function startLibreOffice(
  staging: string,
  image: string,
  engineHost: string,
  expectedVersion: string,
  fonts: readonly Font[],
): Promise<PresentationHosts["libreoffice"] & { dispose(): Promise<void> }> {
  const linuxCase = join(staging, "linux-case");
  const fontDir = join(linuxCase, "fonts");
  await mkdir(fontDir, { recursive: true });
  await writeFile(join(linuxCase, "fonts.conf"), fontconfig);
  for (const { fileName, bytes } of fonts)
    await writeFile(join(fontDir, fileName), bytes, { flag: "wx" });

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
    for (const [index, { fileName, sha256 }] of fonts.entries()) {
      const checksum = await run("sha256sum", expectedPaths[index]!);
      if (checksum.split(/\s/u, 1)[0] !== sha256)
        throw new Error(
          `LibreOffice container font SHA-256 mismatch: ${fileName}`,
        );
    }

    const [
      banner,
      fontconfigVersion,
      os,
      kernel,
      architecture,
      nodeVersion,
      collectorImageId,
    ] = await Promise.all([
      run("soffice", "--version"),
      exec("docker", ["exec", container, "fc-list", "--version"]).then(
        ({ stdout, stderr }) => (stdout || stderr).trim(),
      ),
      run("cat", "/etc/debian_version"),
      run("uname", "-r"),
      run("uname", "-m"),
      run("node", "--version"),
      docker(["inspect", "--format", "{{.Image}}", container]),
    ]);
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

    return {
      version,
      environment: {
        collectorImageId,
        os: `Debian ${os}`,
        kernel,
        architecture,
        nodeVersion,
        libreofficeVersion: banner,
        fontconfigVersion,
      },
      dispose,
      async exportSlides({ pptx, width, height, pages }) {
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
      async saveAs(pptx) {
        await upload(pptx);
        const containerRebuilt = `${containerOutput}.pptx`;
        await invoke("saveAs", "--output", containerRebuilt);
        const localOutput = join(staging, "libreoffice-rebuilt.pptx");
        await docker(["cp", `${container}:${containerRebuilt}`, localOutput]);
        return readFile(localOutput);
      },
    };
  } catch (error) {
    await dispose();
    throw error;
  }
}
