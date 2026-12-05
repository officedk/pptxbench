import { unzipSync } from "fflate";
import { z } from "zod";

import { EngineHostError } from "./error.ts";
import {
  pdfRasterizerDescription,
  rasterizePdf,
  validateSlideExportOptions,
} from "./rasterize.ts";
import { SshTunnel, connection } from "./ssh.ts";

export { deployEngineHost } from "./deploy.ts";
export { EngineHostError } from "./error.ts";
export { LibreOfficeHost } from "./libreoffice.ts";
export { rasterizePdf } from "./rasterize.ts";
export {
  diffPptxArchives,
  diffXmlParts,
  resavePptxDirectory,
  type ArchiveDifferences,
  type ArchiveDifferenceSummary,
  type ResavedFileDiff,
  type ResavedPartDiff,
  type ResaveDiffReport,
  type ResaveDiffSummary,
  type ResaveHost,
  type XmlDifference,
  type XmlDifferenceKind,
  type XmlDifferenceType,
} from "./resave-diff.ts";

export type WindowsEngine = "powerpoint" | "wps";

export interface EngineHostOptions {
  /** Explicit connection settings take precedence over the environment. */
  endpoint?: string;
  sshKey?: string;
  ports?: Partial<Record<WindowsEngine, number>>;
}

export interface SlideExportOptions {
  width: number;
  height: number;
  /** One-based slide numbers in output order. Omit to export every slide. */
  pages?: readonly number[];
}

export interface ExportSlidesRequest extends SlideExportOptions {
  pptx: Uint8Array;
}

export interface ExportedSlide {
  page: number;
  png: Uint8Array;
}

export interface SlideExport {
  slides: ExportedSlide[];
  exportDescription: string;
}

export interface DesktopSession {
  sessionId: string;
  slideCount: number;
}

export type SlideshowStep = (
  | { action: "capture" | "next" | "previous" }
  | { action: "goto"; page: number }
) & { settleMs?: number };

export type ComValue = string | number | boolean | null;

/** Apply each step to the presentation or the COM object returned by the preceding step. */
export type ComStep =
  | { get: string }
  | { call: string; args?: readonly ComValue[] }
  | { set: string; value: ComValue };

const pptxType =
  "application/vnd.openxmlformats-officedocument.presentationml.presentation";

const desktopSession = z.object({
  sessionId: z.string().min(1),
  slideCount: z.number().int().nonnegative(),
});
const comResult = z.object({
  value: z.union([z.string(), z.number(), z.boolean(), z.null()]),
});

/** A font that must be installed machine-wide with the given SHA-256. */
export interface RequiredFont {
  fileName: string;
  sha256: string;
}

export interface PreflightRequirements {
  osVersion: string;
  version: string;
  fonts: readonly RequiredFont[];
}

const preflightReport = z.object({
  engine: z.enum(["powerpoint", "wps"]),
  osVersion: z.string(),
  version: z.string(),
  sessionId: z.number().int().positive(),
  signature: z.literal("Valid"),
  signer: z.string().min(1),
  fonts: z.array(
    z.object({
      fileName: z.string(),
      sha256: z.string(),
      // Daemons deployed before machine-only font verification omit the scope.
      // The client rejects those reports instead of assuming a valid install;
      // only "machine" satisfies a requirement.
      scope: z.enum(["machine", "user"]).optional(),
    }),
  ),
});

export type PreflightReport = z.infer<typeof preflightReport>;

const failure = z.object({
  code: z.string(),
  message: z.string(),
  details: z.record(z.string(), z.unknown()).optional(),
});

export class EngineHost {
  readonly #endpoint: URL;
  readonly #tunnel: SshTunnel | undefined;
  #disposed = false;

  constructor(options: EngineHostOptions = {}) {
    const settings = connection(options);
    this.#endpoint = settings.endpoint;
    if (settings.endpoint.protocol === "ssh:")
      this.#tunnel = new SshTunnel(settings);
  }

  async preflight(
    engine: WindowsEngine,
    requirements: PreflightRequirements,
  ): Promise<PreflightReport> {
    const response = await this.#request(
      engine,
      "/preflight",
      json(requirements),
    );
    const report = await this.#readJson(response, preflightReport);
    if (report.engine !== engine) {
      throw new EngineHostError(
        "engine-mismatch",
        "The endpoint serves a different engine.",
      );
    }
    if (
      report.osVersion !== requirements.osVersion ||
      report.version !== requirements.version
    ) {
      throw new EngineHostError(
        "version-mismatch",
        "The host reports an unexpected OS or engine version.",
        {
          expectedOsVersion: requirements.osVersion,
          expectedVersion: requirements.version,
          actualOsVersion: report.osVersion,
          actualVersion: report.version,
        },
      );
    }
    for (const font of requirements.fonts) {
      const actual = report.fonts.find(
        (candidate) => candidate.fileName === font.fileName,
      );
      if (!actual) {
        throw new EngineHostError(
          "font-mismatch",
          "The host did not verify a required font.",
          {
            fileName: font.fileName,
          },
        );
      }
      if (actual.scope === "user") {
        throw new EngineHostError(
          "font-scope",
          `Required font ${font.fileName} is installed at user scope; install it at machine scope before collecting.`,
          {
            fileName: font.fileName,
            scope: actual.scope,
          },
        );
      }
      if (actual.scope !== "machine") {
        throw new EngineHostError(
          "protocol",
          "The host did not report the installation scope of a required font.",
          {
            fileName: font.fileName,
          },
        );
      }
      if (actual.sha256.toLowerCase() !== font.sha256.toLowerCase()) {
        throw new EngineHostError(
          "font-mismatch",
          "The host did not verify a required font.",
          {
            fileName: font.fileName,
          },
        );
      }
    }
    return report;
  }

  async exportSlides(
    engine: WindowsEngine,
    options: ExportSlidesRequest,
  ): Promise<SlideExport> {
    const { pptx, width, height, pages } = options;
    validateSlideExportOptions(options);
    const query = new URLSearchParams({
      width: String(width),
      height: String(height),
    });
    if (pages) query.set("pages", pages.join(","));
    const response = await this.#request(
      engine,
      `/exportSlides?${query.toString()}`,
      upload(pptx),
    );
    const data = new Uint8Array(await response.arrayBuffer());
    try {
      const contentType = response.headers.get("Content-Type");
      if (engine === "wps" && contentType === "application/pdf") {
        const pageCount = response.headers.get("X-Pptx-Slide-Count");
        const slides = await rasterizePdf(
          data,
          options,
          pageCount === null ? undefined : Number(pageCount),
        );
        return {
          slides,
          exportDescription: `WPS vector PDF rendered with ${pdfRasterizerDescription}`,
        };
      }
      if (engine === "powerpoint" && contentType === "application/zip") {
        const archive = unzipSync(data);
        const outputPages = Object.keys(archive)
          .map((entry) => {
            if (!/^[1-9][0-9]*\.png$/.test(entry))
              throw new Error("Unexpected file in slide archive.");
            return Number.parseInt(entry, 10);
          })
          .sort((left, right) => left - right);
        const slides = (pages ?? outputPages).map((page) => {
          const png = archive[`${page}.png`];
          if (!png || !pngSize(png, width, height)) {
            throw new Error(
              `Slide ${page} is missing or has unexpected PNG dimensions.`,
            );
          }
          return { page, png };
        });
        if (!slides.length || outputPages.length !== slides.length)
          throw new Error("Unexpected slide count.");
        return {
          slides,
          exportDescription: "PowerPoint Slide.Export native PNG",
        };
      }
      throw new Error("Unexpected slide export media type.");
    } catch (error) {
      throw new EngineHostError(
        "invalid-export",
        "Cannot read exported slides.",
        { cause: String(error) },
      );
    }
  }

  /** Open an isolated copy. Close the returned session when the desktop work finishes. */
  async open(
    engine: WindowsEngine,
    { pptx, visible = true }: { pptx: Uint8Array; visible?: boolean },
  ): Promise<DesktopSession> {
    const response = await this.#request(
      engine,
      `/open?visible=${String(visible)}`,
      upload(pptx),
    );
    return this.#readJson(response, desktopSession);
  }

  /** Discard unsaved edits and release the desktop session. */
  async close(engine: WindowsEngine, sessionId: string): Promise<void> {
    const response = await this.#request(engine, "/close", json({ sessionId }));
    if (response.status !== 204) {
      throw new EngineHostError(
        "protocol",
        "Expected an empty close response.",
      );
    }
  }

  /** Save a PPTX copy while keeping the original session open. */
  async saveAs(engine: WindowsEngine, sessionId: string): Promise<Uint8Array> {
    return this.#readBinary(engine, "/saveAs", { sessionId }, pptxType);
  }

  /** Capture the visible editor window as PNG. */
  async captureWindow(
    engine: WindowsEngine,
    sessionId: string,
  ): Promise<Uint8Array> {
    return this.#readBinary(
      engine,
      "/captureWindow",
      { sessionId },
      "image/png",
    );
  }

  /** Start a full-screen show, capture a PNG per step, then exit the show. */
  async runSlideshow(
    engine: WindowsEngine,
    sessionId: string,
    steps: readonly SlideshowStep[],
  ): Promise<Uint8Array[]> {
    if (!steps.length) {
      throw new EngineHostError(
        "invalid-slideshow",
        "Specify at least one slideshow step.",
      );
    }
    const bytes = await this.#readBinary(
      engine,
      "/runSlideshow",
      { sessionId, steps },
      "application/zip",
    );
    try {
      const archive = unzipSync(bytes);
      if (Object.keys(archive).length !== steps.length)
        throw new Error("Unexpected frame count.");
      return steps.map((_, index) => {
        const frame = archive[`${index + 1}.png`];
        if (!frame?.length)
          throw new Error(`Slideshow step ${index + 1} is missing.`);
        return frame;
      });
    } catch (error) {
      throw new EngineHostError("protocol", "Cannot read slideshow frames.", {
        cause: String(error),
      });
    }
  }

  /** Evaluate a member chain rooted at the open presentation and return a scalar result. */
  async evalCom(
    engine: WindowsEngine,
    sessionId: string,
    expression: readonly ComStep[],
  ): Promise<ComValue> {
    const response = await this.#request(
      engine,
      "/evalCom",
      json({ sessionId, expression }),
    );
    const { value } = await this.#readJson(response, comResult);
    return value;
  }

  async #readBinary(
    engine: WindowsEngine,
    path: string,
    input: unknown,
    contentType: string,
  ): Promise<Uint8Array> {
    const response = await this.#request(engine, path, json(input));
    if (response.headers.get("Content-Type") !== contentType) {
      throw new EngineHostError(
        "protocol",
        "The engine host returned an unexpected media type.",
        { path },
      );
    }
    return new Uint8Array(await response.arrayBuffer());
  }

  async #readJson<Schema extends z.ZodType>(
    response: Response,
    schema: Schema,
  ): Promise<z.output<Schema>> {
    const body = schema.safeParse(await response.json().catch(() => undefined));
    if (!body.success) {
      throw new EngineHostError(
        "protocol",
        "The engine host returned an invalid response.",
        {
          issues: body.error.issues,
        },
      );
    }
    return body.data;
  }

  async #request(
    engine: WindowsEngine,
    path: string,
    init: RequestInit,
  ): Promise<Response> {
    if (this.#disposed)
      throw new EngineHostError(
        "disposed",
        "The engine host client is closed.",
      );
    const endpoint = this.#tunnel
      ? await this.#tunnel.endpoint(engine)
      : this.#endpoint;
    let response: Response;
    try {
      const headers = new Headers(init.headers);
      headers.set("X-Pptx-Engine", engine);
      response = await fetch(new URL(path, endpoint), {
        ...init,
        headers,
        redirect: "error",
      });
    } catch (error) {
      throw new EngineHostError("transport", "Cannot reach the engine host.", {
        cause: String(error),
      });
    }
    if (response.ok) return response;

    const body = failure.safeParse(
      await response.json().catch(() => undefined),
    );
    if (!body.success) {
      throw new EngineHostError(
        "protocol",
        "The engine host returned an invalid error.",
        {
          status: response.status,
        },
      );
    }
    throw new EngineHostError(
      body.data.code,
      body.data.message,
      body.data.details,
    );
  }

  /** End this client's SSH connection. Close remote desktop sessions explicitly before disposing. */
  dispose(): void {
    this.#disposed = true;
    this.#tunnel?.dispose();
  }
}

function json(value: unknown): RequestInit {
  return {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify(value),
  };
}

function upload(pptx: Uint8Array): RequestInit {
  return {
    method: "POST",
    headers: { "Content-Type": pptxType },
    body: Buffer.from(pptx),
  };
}

function pngSize(bytes: Uint8Array, width: number, height: number): boolean {
  const header = Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  return (
    header.length >= 24 &&
    header.readBigUInt64BE(0) === 0x89504e470d0a1a0an &&
    header.toString("ascii", 12, 16) === "IHDR" &&
    header.readUInt32BE(16) === width &&
    header.readUInt32BE(20) === height
  );
}
