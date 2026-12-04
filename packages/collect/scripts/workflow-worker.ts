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
import { sdkSummary, skillSummary, verifySummary } from "./inspection.ts";
import { verifyPreviews } from "./previews.ts";
import { openProject } from "./project.ts";
import { makeSdkDeck } from "./sdk-deck.ts";

const exec = promisify(execFile);
const upstream = new URL("../../vendor/pptx/scripts/", import.meta.url);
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
    );
  }
}

function python(file: string, args: string[]): Promise<string> {
  return command("python", [fileURLToPath(new URL(file, upstream)), ...args]);
}

async function workflow({
  project,
  output,
  run,
}: Round): Promise<CompletedRound> {
  const pptx = join(output, "deck.pptx");
  const env = { ...process.env, PPTXBENCH_PROJECT: project };
  // The SDK and CLI perform contract validation while generating the deck.
  const phases = { generate: 0, validate: 0, render: 0, inspect: 0 };
  async function time<T>(
    phase: keyof typeof phases,
    operation: () => Promise<T>,
  ): Promise<T> {
    const start = process.hrtime.bigint();
    const result = await operation();
    phases[phase] = Number(process.hrtime.bigint() - start);
    return result;
  }
  const sdkEntry = "@officedk/pptxdk";
  const sdkNodeEntry = "@officedk/pptxdk/node";
  const pages =
    run.track === "revise-single-slide" ? [...run.pages] : undefined;
  if (run.group === "anthropic-pptx-skill") {
    await time("generate", () => generateAnthropic(pptx, openProject(project)));
    await time("validate", () => python("office/validate.py", [pptx]));
    await time("render", async () => {
      await python("office/soffice.py", [
        "--headless",
        "--convert-to",
        "pdf",
        "--outdir",
        output,
        pptx,
      ]);
      const range = pages
        ? ["-f", String(pages[0]), "-l", String(pages[0])]
        : [];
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
    });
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
    const summaries =
      run.group === "anthropic-pptx-skill"
        ? skillSummary(await python("slide_text.py", [pptx]))
        : await sdkSummary(await readFile(pptx));
    const slides = openProject(project);
    verifySummary(slides, summaries);
  });
  return { phases };
}

process.on("message", (input: Round) => {
  void workflow(input)
    .catch((error: unknown): RoundResult => ({
      error:
        error instanceof Error ? (error.stack ?? error.message) : String(error),
    }))
    .then((result) => process.send?.(result));
});
