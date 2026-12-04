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
} from "../src/index.ts";
import { generateAnthropic } from "./anthropic.ts";
import { openProject, tableRows } from "./project.ts";
import { makeSdkDeck } from "./sdk-deck.ts";

const exec = promisify(execFile);
const upstream = new URL("../../vendor/pptx/scripts/", import.meta.url);
const deckSource = fileURLToPath(new URL("deck-source.ts", import.meta.url));

type SdkSlide = {
  objects: readonly {
    text?: string;
    table?: { cells: readonly { text: string }[] };
  }[];
};
type Resolution = { report: { slides: readonly SdkSlide[] } };
type ValidatedSlide = {
  objects: readonly {
    text?: { text: string };
    table?: { cells: readonly (readonly string[])[] };
  }[];
};
type Validation = {
  errors: readonly unknown[];
  slides: readonly ValidatedSlide[];
};

export type Round = {
  project: string;
  output: string;
  run: WorkflowRun;
};
export type RoundResult =
  | { phases: WorkflowSample["phases"] }
  | { error: string };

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

async function validate(pptx: string): Promise<Validation> {
  const entry = "@pptxdk/validation";
  const { validatePptx } = (await import(entry)) as {
    validatePptx: (bytes: Uint8Array) => Promise<Validation>;
  };
  const result = await validatePptx(await readFile(pptx));
  if (result.errors.length > 0)
    throw new Error(
      `Independent PPTX validation failed: ${JSON.stringify(result.errors)}`,
    );
  return result;
}

async function workflow({ project, output, run }: Round): Promise<RoundResult> {
  const pptx = join(output, "deck.pptx");
  const env = { ...process.env, PPTXBENCH_PROJECT: project };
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
  let text: string[];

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
    text = await time("inspect", async () => {
      const markdown = await python("slide_text.py", [pptx]);
      if (/\bnot readable \(/u.test(markdown)) throw new Error(markdown);
      return markdown.split(/<!-- Slide number: \d+ -->/u).slice(1);
    });
  } else if (run.group === "pptxdk-cli") {
    await time("generate", () =>
      command("pptxdk", ["build", deckSource, "--out", pptx], env),
    );
    const validated = await time("validate", () => validate(pptx));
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
    text = await time("inspect", () =>
      Promise.resolve(
        validated.slides.map(({ objects }) =>
          objects
            .flatMap(({ text, table }) => [
              text?.text,
              ...(table?.cells.flat() ?? []),
            ])
            .join("\n"),
        ),
      ),
    );
  } else {
    const resolution = await time("generate", async () => {
      const [{ emit }, { resolve }] = await Promise.all([
        import(sdkEntry) as Promise<{
          emit: (resolution: Resolution) => Promise<{ pptx: Uint8Array }>;
        }>,
        import(sdkNodeEntry) as Promise<{
          resolve: (deck: object) => Promise<Resolution>;
        }>,
      ]);
      const resolved = await resolve(await makeSdkDeck(openProject(project)));
      await writeFile(pptx, (await emit(resolved)).pptx);
      return resolved;
    });
    await time("validate", () => validate(pptx));
    await time("render", async () => {
      const { paintPng } = (await import(sdkNodeEntry)) as {
        paintPng: (
          resolution: Resolution,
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
    text = await time("inspect", () =>
      Promise.resolve(
        resolution.report.slides.map(({ objects }) =>
          objects
            .flatMap(({ text, table }) => [
              text,
              ...(table?.cells.map((cell) => cell.text) ?? []),
            ])
            .join("\n"),
        ),
      ),
    );
  }

  await timeTextCheck(project, text, phases);
  return { phases };
}

async function timeTextCheck(
  project: string,
  text: string[],
  phases: WorkflowSample["phases"],
): Promise<void> {
  const start = process.hrtime.bigint();
  const pages = openProject(project);
  if (text.length !== pages.length)
    throw new Error(
      `Expected ${pages.length} text summaries, found ${text.length}`,
    );
  for (const [index, page] of pages.entries()) {
    const summary = text[index]!.replace(/\s+/gu, " ");
    for (const expected of [
      page.title,
      page.lead.trim(),
      page.detail,
      ...tableRows(page).flat(),
    ]) {
      if (!summary.includes(expected))
        throw new Error(
          `Slide ${page.number} text is missing ${JSON.stringify(expected)} from ${JSON.stringify(summary)}`,
        );
    }
  }
  phases.inspect += Number(process.hrtime.bigint() - start);
}

process.on("message", (input: Round) => {
  void workflow(input)
    .catch((error: unknown): RoundResult => ({
      error:
        error instanceof Error ? (error.stack ?? error.message) : String(error),
    }))
    .then((result) => process.send?.(result));
});
