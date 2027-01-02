import { execFile } from "node:child_process";
import { readFile, writeFile } from "node:fs/promises";
import { join } from "node:path";
import { fileURLToPath } from "node:url";
import { promisify } from "node:util";

import {
  workflowDpi,
  workflowSize,
  type WorkflowRun,
  type WorkflowSample,
} from "../src/workflow.ts";
import { generateAnthropic } from "./anthropic.ts";
import {
  skillSummary,
  sdkSummary,
  verifyImages,
  verifySummary,
} from "./inspection.ts";
import { createPhaseTimer } from "./phases.ts";
import { writePptMasterProject } from "./ppt-master.ts";
import { verifyPreviews } from "./previews.ts";
import { openProject } from "./project.ts";
import { makeSdkDeck } from "./sdk-deck.ts";

const exec = promisify(execFile);
const upstream = new URL("../../vendor/pptx/scripts/", import.meta.url);
const pptMasterUpstream = new URL(
  "../../vendor/ppt-master/scripts/",
  import.meta.url,
);
const deckSource = fileURLToPath(new URL("deck-source.ts", import.meta.url));

export type Round = {
  project: string;
  output: string;
  run: WorkflowRun;
};
export type CompletedRound = {
  phases: WorkflowSample["phases"];
  inspectedPages?: WorkflowSample["artifacts"]["pages"];
};
export type RoundResult = CompletedRound | { error: string };

async function command(
  file: string,
  args: string[],
  env = process.env,
): Promise<string> {
  try {
    const { stdout } = await exec(file, args, {
      env,
      maxBuffer: 8 * 1024 * 1024,
    });
    return stdout;
  } catch (error) {
    const execution = error as Error & { stdout?: string; stderr?: string };
    throw new Error(
      [execution.message, execution.stdout, execution.stderr]
        .filter(Boolean)
        .join("\n"),
      { cause: error },
    );
  }
}

function python(file: string, args: string[]): Promise<string> {
  return command("python", [fileURLToPath(new URL(file, upstream)), ...args]);
}

function pptMasterPython(file: string, args: string[]): Promise<string> {
  return command("python", [
    fileURLToPath(new URL(file, pptMasterUpstream)),
    ...args,
  ]);
}

/** Rasterize the written deck with headless LibreOffice and pdftoppm. */
async function renderLibreOffice(
  pptx: string,
  output: string,
  pages?: readonly number[],
) {
  await python("office/soffice.py", [
    "--headless",
    "--convert-to",
    "pdf",
    "--outdir",
    output,
    pptx,
  ]);
  const range = pages ? ["-f", String(pages[0]), "-l", String(pages[0])] : [];
  await command("pdftoppm", [
    "-png",
    "-r",
    String(workflowDpi),
    // LibreOffice can round the PDF MediaBox a fraction of a point up.
    // Bound the raster to the deck's true 150 DPI dimensions without resampling.
    "-W",
    String(workflowSize.width),
    "-H",
    String(workflowSize.height),
    ...range,
    join(output, "deck.pdf"),
    join(output, "page"),
  ]);
}

/** Run one workflow round in a fresh worker process and report phase timings. */
export async function runWorkflowRound({
  project,
  output,
  run,
}: Round): Promise<CompletedRound> {
  const pptx = join(output, "deck.pptx");
  const env = { ...process.env, PPTXBENCH_PROJECT: project };
  // The SDK and CLI perform contract validation while generating the deck.
  const { phases, time } = createPhaseTimer();
  const sdkEntry = "@officedk/pptxdk";
  const sdkNodeEntry = "@officedk/pptxdk/node";
  const pages =
    run.track === "revise-single-slide" ? [...run.pages] : undefined;
  if (run.group === "anthropic-pptx-skill") {
    await time("generate", () => generateAnthropic(pptx, openProject(project)));
    await time("validate", () => python("office/validate.py", [pptx]));
    await time("render", () => renderLibreOffice(pptx, output, pages));
  } else if (run.group === "ppt-master") {
    const projectDirectory = await time("generate", () =>
      writePptMasterProject(output, openProject(project)),
    );
    await time("validate", () =>
      pptMasterPython("svg_quality_checker.py", [
        projectDirectory,
        "--quick-generate",
        "--canonical-authoring",
        "--stage",
        "final",
        "--json",
      ]),
    );
    await time("generate", () =>
      pptMasterPython("svg_to_pptx.py", [
        projectDirectory,
        "--quick-generate",
        "--no-notes",
        "--native-charts-and-tables",
        "-o",
        pptx,
      ]),
    );
    await time("validate", () => python("office/validate.py", [pptx]));
    await time("render", () => renderLibreOffice(pptx, output, pages));
  } else if (run.group === "pptxdk-cli") {
    await time("generate", () =>
      command("pptxdk", ["build", deckSource, "--out", pptx], env),
    );
    await time("render", () =>
      command(
        "pptxdk",
        [
          "preview",
          deckSource,
          "--out-dir",
          output,
          "--dpi",
          String(workflowDpi),
          ...(pages ? ["--pages", pages.join(",")] : []),
        ],
        env,
      ),
    );
  } else {
    const resolution = await time("generate", async () => {
      const [{ emit }, { resolve }] = await Promise.all([
        import(sdkEntry) as Promise<{
          emit: (resolution: object) => Promise<{ pptx: Uint8Array }>;
        }>,
        import(sdkNodeEntry) as Promise<{
          resolve: (deck: object) => Promise<object>;
        }>,
      ]);
      const resolved = await resolve(await makeSdkDeck(openProject(project)));
      await writeFile(pptx, (await emit(resolved)).pptx);
      return resolved;
    });
    await time("render", async () => {
      const { paintPng } = (await import(sdkNodeEntry)) as {
        paintPng: (
          resolution: object,
          options: { dpi: number; pages?: number[] },
        ) => Promise<{
          pages: readonly {
            page: number;
            png?: Uint8Array;
            errors: readonly unknown[];
          }[];
        }>;
      };
      const result = await paintPng(resolution, {
        dpi: workflowDpi,
        ...(pages ? { pages } : {}),
      });
      for (const page of result.pages) {
        if (!page.png || page.errors.length > 0)
          throw new Error(`PNG preview failed: ${JSON.stringify(page.errors)}`);
        await writeFile(join(output, `page-${page.page}.png`), page.png);
      }
    });
  }

  if (pages) {
    const inspectedPages = await time("inspect", () =>
      verifyPreviews(output, pages),
    );
    return { phases, inspectedPages };
  }
  await time("inspect", async () => {
    const archive = await readFile(pptx);
    const summaries =
      run.group === "anthropic-pptx-skill" || run.group === "ppt-master"
        ? skillSummary(await python("slide_text.py", [pptx]))
        : await sdkSummary(archive);
    const slides = openProject(project);
    verifySummary(slides, summaries);
    await verifyImages(archive, slides);
  });
  return { phases };
}

process.on("message", (input: Round) => {
  void runWorkflowRound(input)
    .catch((error: unknown): RoundResult => ({
      error:
        error instanceof Error ? (error.stack ?? error.message) : String(error),
    }))
    .then((result) => process.send?.(result));
});
