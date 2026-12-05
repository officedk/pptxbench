#!/usr/bin/env node
import { mkdir, readFile, writeFile } from "node:fs/promises";
import { join } from "node:path";
import { parseArgs } from "node:util";

import {
  EngineHost,
  EngineHostError,
  LibreOfficeHost,
  deployEngineHost,
  resavePptxDirectory,
  type ComStep,
  type ExportSlidesRequest,
  type PreflightRequirements,
  type SlideExport,
  type SlideshowStep,
} from "./index.ts";

const help = `Usage: pptx-engine-host <command> <powerpoint|wps|libreoffice> [options]

  deploy        Install or update both Windows tasks over SSH (omit engine)
  preflight     --requirements <json>
  exportSlides  --input <pptx> --output <folder> --width <px> --height <px> [--pages <1,2,...>]
  open          --input <pptx> [--hidden]
  close         --session <id>
  saveAs        --session <id> --output <pptx>
  resaveDiff    --input <pptx-directory> [--output <json>]
  captureWindow --session <id> --output <png>
  runSlideshow  --session <id> --steps <json> --output <folder>
  evalCom       --session <id> --expression <json>

LibreOffice in the Linux collector image supports exportSlides and:
  saveAs libreoffice --input <pptx> --output <pptx>

Connection: --endpoint <url> or PPTX_ENGINE_HOST
SSH options: --ssh-key <path>, --powerpoint-port <port>, --wps-port <port>
Environment: PPTX_ENGINE_SSH_KEY, PPTX_ENGINE_POWERPOINT_PORT, PPTX_ENGINE_WPS_PORT
`;

async function run(args: string[]): Promise<void> {
  const {
    positionals: [command, engine, ...extra],
    values,
  } = parseArgs({
    args,
    allowPositionals: true,
    options: {
      help: { type: "boolean", short: "h" },
      endpoint: { type: "string" },
      "ssh-key": { type: "string" },
      "powerpoint-port": { type: "string" },
      "wps-port": { type: "string" },
      requirements: { type: "string" },
      input: { type: "string" },
      output: { type: "string" },
      width: { type: "string" },
      height: { type: "string" },
      pages: { type: "string" },
      hidden: { type: "boolean" },
      session: { type: "string" },
      steps: { type: "string" },
      expression: { type: "string" },
    },
  });
  if (values.help || !command) {
    process.stdout.write(help);
    return;
  }
  const connection = {
    ...(values.endpoint ? { endpoint: values.endpoint } : {}),
    ...(values["ssh-key"] ? { sshKey: values["ssh-key"] } : {}),
    ports: {
      ...(values["powerpoint-port"] === undefined
        ? {}
        : { powerpoint: Number(values["powerpoint-port"]) }),
      ...(values["wps-port"] === undefined
        ? {}
        : { wps: Number(values["wps-port"]) }),
    },
  };
  if (command === "deploy" && !engine) {
    print(await deployEngineHost(connection));
    return;
  }
  if (
    extra.length ||
    (engine !== "powerpoint" && engine !== "wps" && engine !== "libreoffice")
  ) {
    throw new EngineHostError(
      "usage",
      "Specify powerpoint, wps, or libreoffice.",
    );
  }
  const required = (key: keyof typeof values): string => {
    const value = values[key];
    if (typeof value !== "string" || !value) {
      throw new EngineHostError("usage", `Specify --${key}.`);
    }
    return value;
  };
  const exportSlides = async (
    render: (request: ExportSlidesRequest) => Promise<SlideExport>,
  ): Promise<void> => {
    const output = required("output");
    const { slides, exportDescription } = await render({
      pptx: await readFile(required("input")),
      width: Number(required("width")),
      height: Number(required("height")),
      ...(values.pages === undefined
        ? {}
        : { pages: values.pages.split(",").map(Number) }),
    });
    await mkdir(output, { recursive: true });
    for (const { page, png } of slides)
      await writeFile(join(output, `${page}.png`), png);
    print({ exportDescription, pages: slides.map(({ page }) => page) });
  };
  if (engine === "libreoffice") {
    const host = new LibreOfficeHost();
    switch (command) {
      case "exportSlides":
        await exportSlides((request) => host.exportSlides(request));
        return;
      case "saveAs":
        await writeFile(
          required("output"),
          await host.saveAs(await readFile(required("input"))),
        );
        return;
      default:
        throw new EngineHostError(
          "usage",
          `Unknown LibreOffice command: ${command}.`,
        );
    }
  }
  const host = new EngineHost(connection);
  try {
    switch (command) {
      case "preflight":
        print(
          await host.preflight(
            engine,
            await readJson<PreflightRequirements>(required("requirements")),
          ),
        );
        break;
      case "exportSlides":
        await exportSlides((request) => host.exportSlides(engine, request));
        break;
      case "open":
        print(
          await host.open(engine, {
            pptx: await readFile(required("input")),
            visible: !values.hidden,
          }),
        );
        break;
      case "close":
        await host.close(engine, required("session"));
        break;
      case "saveAs":
        await writeFile(
          required("output"),
          await host.saveAs(engine, required("session")),
        );
        break;
      case "resaveDiff": {
        const report = await resavePptxDirectory(
          host,
          engine,
          required("input"),
        );
        const json = `${JSON.stringify(report, null, 2)}\n`;
        if (values.output === undefined) process.stdout.write(json);
        else await writeFile(values.output, json);
        if (report.summary.failures) process.exitCode = 1;
        break;
      }
      case "captureWindow":
        await writeFile(
          required("output"),
          await host.captureWindow(engine, required("session")),
        );
        break;
      case "runSlideshow": {
        const output = required("output");
        const steps = await readJson<SlideshowStep[]>(required("steps"));
        const frames = await host.runSlideshow(
          engine,
          required("session"),
          steps,
        );
        await mkdir(output, { recursive: true });
        for (const [index, frame] of frames.entries())
          await writeFile(join(output, `${index + 1}.png`), frame);
        print({ frames: frames.length });
        break;
      }
      case "evalCom":
        print({
          value: await host.evalCom(
            engine,
            required("session"),
            await readJson<ComStep[]>(required("expression")),
          ),
        });
        break;
      default:
        throw new EngineHostError("usage", `Unknown command: ${command}.`);
    }
  } finally {
    host.dispose();
  }
}

async function readJson<T>(path: string): Promise<T> {
  return JSON.parse(await readFile(path, "utf8")) as T;
}

function print(value: unknown): void {
  process.stdout.write(`${JSON.stringify(value)}\n`);
}

try {
  await run(process.argv.slice(2));
} catch (error) {
  const failure =
    error instanceof EngineHostError
      ? { code: error.code, message: error.message, details: error.details }
      : {
          code: "cli",
          message: error instanceof Error ? error.message : String(error),
        };
  process.stderr.write(`${JSON.stringify(failure)}\n`);
  process.exitCode = 1;
}
