import { execFile } from "node:child_process";
import { mkdir, mkdtemp, readFile, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { pathToFileURL } from "node:url";
import { promisify } from "node:util";

import { EngineHostError } from "./error.ts";
import type { ExportSlidesRequest, SlideExport } from "./index.ts";
import {
  pdfRasterizerDescription,
  rasterizePdf,
  validateSlideExportOptions,
} from "./rasterize.ts";

const exec = promisify(execFile);
// Include hidden slides so PDF page numbers still refer to source slide numbers.
const pdfFilter =
  'pdf:impress_pdf_Export:{"ExportHiddenSlides":{"type":"boolean","value":"true"}}';
const pptxFilter = "pptx:Impress MS PowerPoint 2007 XML";

/** Use the LibreOffice Impress and font configuration of the Linux collector image. */
export class LibreOfficeHost {
  async exportSlides(options: ExportSlidesRequest): Promise<SlideExport> {
    validateSlideExportOptions(options);
    const pdf = await convert(options.pptx, "pdf", pdfFilter);
    try {
      const slides = await rasterizePdf(pdf, options);
      if (!slides.length) throw new Error("The PDF contains no slides.");
      return {
        slides,
        exportDescription: `LibreOffice Impress vector PDF rendered with ${pdfRasterizerDescription}`,
      };
    } catch (error) {
      throw new EngineHostError(
        "invalid-export",
        "Cannot read exported slides.",
        {
          cause: String(error),
        },
      );
    }
  }

  /** Open and resave a presentation as PPTX in an isolated headless session. */
  saveAs(pptx: Uint8Array): Promise<Uint8Array> {
    return convert(pptx, "pptx", pptxFilter);
  }
}

async function convert(
  pptx: Uint8Array,
  extension: "pdf" | "pptx",
  filter: string,
): Promise<Uint8Array> {
  const workspace = await mkdtemp(join(tmpdir(), "pptxbench-libreoffice-"));
  const input = join(workspace, "presentation.pptx");
  const output = join(workspace, "output");
  // A separate profile prevents other Impress processes from intercepting the command.
  const profile = pathToFileURL(join(workspace, "profile"));
  let diagnostics = "";
  try {
    await mkdir(output);
    await writeFile(input, pptx);
    const { stderr, stdout } = await exec(
      "soffice",
      [
        `-env:UserInstallation=${profile.href}`,
        "--headless",
        "--convert-to",
        filter,
        "--outdir",
        output,
        input,
      ],
      { cwd: workspace },
    );
    diagnostics = [stdout.trim(), stderr.trim()].filter(Boolean).join("\n");
    // LibreOffice can exit successfully even if it did not write the output.
    const converted = await readFile(join(output, `presentation.${extension}`));
    if (!converted.length) throw new Error("The converted document is empty.");
    return converted;
  } catch (error) {
    throw new EngineHostError(
      "libreoffice-conversion",
      `LibreOffice could not convert the presentation to ${extension.toUpperCase()}.`,
      { cause: String(error), ...(diagnostics ? { diagnostics } : {}) },
    );
  } finally {
    await rm(workspace, { recursive: true, force: true });
  }
}
