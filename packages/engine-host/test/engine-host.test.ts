import assert from "node:assert/strict";
import { execFile } from "node:child_process";
import { createHash } from "node:crypto";
import { once } from "node:events";
import { mkdir, mkdtemp, readFile, rm, writeFile } from "node:fs/promises";
import { createServer } from "node:http";
import { tmpdir } from "node:os";
import { join } from "node:path";
import test, { type TestContext } from "node:test";
import { fileURLToPath } from "node:url";
import { promisify } from "node:util";

import { EngineHost, EngineHostError } from "@pptxbench/engine-host";
import { zipSync } from "fflate";

import {
  commandFixturesPreload,
  commandFixturesVariable,
} from "./command-fixtures.ts";

async function startPreflightHost(
  context: TestContext,
  responseBody: () => unknown,
): Promise<EngineHost> {
  const server = createServer((request, response) => {
    assert.equal(request.url, "/preflight");
    request.resume();
    response.setHeader("Content-Type", "application/json");
    response.end(JSON.stringify(responseBody()));
  });
  server.listen(0, "127.0.0.1");
  await once(server, "listening");
  context.after(() => server.close());
  const address = server.address();
  assert.ok(address && typeof address === "object");
  const host = new EngineHost({ endpoint: `http://127.0.0.1:${address.port}` });
  context.after(() => host.dispose());
  return host;
}

const preflightScript = fileURLToPath(
  new URL("../windows/preflight.ps1", import.meta.url),
);
const powerShellCandidates =
  process.platform === "win32" ? ["pwsh", "powershell.exe"] : ["pwsh"];

/** Quote one literal for a PowerShell command line or single-quoted string. */
function quotePowerShell(value: string): string {
  return `'${value.replaceAll("'", "''")}'`;
}

async function runPowerShell(
  context: TestContext,
  script: string,
): Promise<string | undefined> {
  const run = promisify(execFile);
  for (const executable of powerShellCandidates) {
    try {
      const { stdout } = await run(
        executable,
        [
          "-NoLogo",
          "-NoProfile",
          "-NonInteractive",
          "-ExecutionPolicy",
          "Bypass",
          "-Command",
          `[Console]::OutputEncoding = [Text.Encoding]::UTF8\n${script}`,
        ],
        { timeout: 30_000 },
      );
      return stdout.trim();
    } catch (error) {
      if ((error as NodeJS.ErrnoException).code === "ENOENT") continue;
      throw error;
    }
  }
  if (
    process.env["CI"] === "true" ||
    process.env["PPTXBENCH_REQUIRE_PWSH"] === "1"
  ) {
    throw new Error(
      "PowerShell is required to exercise the Windows preflight font resolver.",
    );
  }
  context.skip(
    "PowerShell is required to exercise the Windows preflight font resolver.",
  );
  return undefined;
}

type FontFolders = {
  store: string;
  userStore: string;
  elsewhere: string;
};

async function createFontFolders(context: TestContext): Promise<FontFolders> {
  const root = await mkdtemp(join(tmpdir(), "engine-host-fonts-"));
  context.after(() => rm(root, { recursive: true, force: true }));
  const store = join(root, "store");
  const userStore = join(root, "user-store");
  const elsewhere = join(root, "elsewhere");
  await Promise.all([mkdir(store), mkdir(userStore), mkdir(elsewhere)]);
  return { store, userStore, elsewhere };
}

async function createFontFile(
  folder: string,
  name: string,
  content = name,
): Promise<{ path: string; sha256: string }> {
  const path = join(folder, name);
  const bytes = Buffer.from(`font fixture: ${content}`);
  await writeFile(path, bytes);
  return { path, sha256: createHash("sha256").update(bytes).digest("hex") };
}

type FontVerification = {
  ok: boolean;
  fonts?: { fileName: string; sha256: string; scope: "machine" | "user" }[];
  code?: string;
  details?: Record<string, unknown>;
};

async function verifyFonts(
  context: TestContext,
  request: {
    store: string;
    userStore: string;
    machine: readonly string[];
    user: readonly string[];
    requirements: {
      fonts: readonly { fileName: string; sha256: string }[];
    };
  },
): Promise<FontVerification | undefined> {
  const folder = await mkdtemp(join(tmpdir(), "engine-host-font-request-"));
  context.after(() => rm(folder, { recursive: true, force: true }));
  const requestPath = join(folder, "request.json");
  await writeFile(requestPath, JSON.stringify(request));
  const output = await runPowerShell(
    context,
    `
$ErrorActionPreference = 'Stop'
# daemon.ps1 supplies Fail before it dot-sources preflight.ps1.
function Fail([string]$Code, [string]$Message, $Details) {
    $errorValue = [InvalidOperationException]::new($Message)
    $errorValue.Data['Code'] = $Code
    if ($null -ne $Details) { $errorValue.Data['Details'] = $Details }
    throw $errorValue
}
. ${quotePowerShell(preflightScript)}
$request = ConvertFrom-Json -InputObject ([IO.File]::ReadAllText(${quotePowerShell(requestPath)}))
$machine = Get-FontCandidates @(foreach ($path in @($request.machine)) { @{ Path = $path } }) ([string]$request.store)
$user = Get-FontCandidates @(foreach ($path in @($request.user)) { @{ Path = $path } }) ([string]$request.userStore)
try {
    $fonts = @(Get-VerifiedFonts $request.requirements $machine $user)
    @{ ok = $true; fonts = $fonts } | ConvertTo-Json -Depth 6 -Compress
} catch {
    @{ ok = $false; code = [string]$_.Exception.Data['Code']; details = $_.Exception.Data['Details'] } | ConvertTo-Json -Depth 6 -Compress
}
`,
  );
  return output === undefined
    ? undefined
    : (JSON.parse(output) as FontVerification);
}

void test("preflight reports the engine version and blocks changed fonts", async (context) => {
  const expected = {
    osVersion: "10.0.26200",
    version: "16.0.1.2",
    fonts: [{ fileName: "Example.ttf", sha256: "a".repeat(64) }],
  };
  const server = createServer(async (request, response) => {
    assert.equal(request.url, "/preflight");
    const chunks = [];
    for await (const chunk of request) chunks.push(chunk);
    const { fonts } = JSON.parse(Buffer.concat(chunks).toString());
    response.setHeader("Content-Type", "application/json");
    if (fonts[0].sha256 === expected.fonts[0]?.sha256) {
      response.end(
        JSON.stringify({
          engine: "powerpoint",
          ...expected,
          sessionId: 1,
          signature: "Valid",
          signer: "Microsoft Corporation",
          fonts: expected.fonts.map((font) => ({ ...font, scope: "machine" })),
        }),
      );
    } else {
      response.writeHead(422);
      response.end(
        JSON.stringify({
          code: "font-mismatch",
          message: "Required font file hash does not match.",
          details: { fileName: "Example.ttf" },
        }),
      );
    }
  });
  server.listen(0, "127.0.0.1");
  await once(server, "listening");
  context.after(() => server.close());
  const address = server.address();
  assert.ok(address && typeof address === "object");
  const host = new EngineHost({ endpoint: `http://127.0.0.1:${address.port}` });
  context.after(() => host.dispose());
  const report = await host.preflight("powerpoint", expected);
  assert.equal(report.version, "16.0.1.2");
  assert.deepEqual(report.fonts, [
    {
      fileName: "Example.ttf",
      sha256: "a".repeat(64),
      scope: "machine",
    },
  ]);
  await assert.rejects(
    host.preflight("powerpoint", {
      ...expected,
      fonts: [{ fileName: "Example.ttf", sha256: "b".repeat(64) }],
    }),
    (error) =>
      error instanceof EngineHostError &&
      error.code === "font-mismatch" &&
      error.details?.fileName === "Example.ttf",
  );
});

void test("preflight rejects required fonts installed for the current user only", async (context) => {
  const requirements = {
    osVersion: "10.0.26200",
    version: "16.0.1.2",
    fonts: [{ fileName: "Example.ttf", sha256: "a".repeat(64) }],
  };
  const server = createServer(async (request, response) => {
    assert.equal(request.url, "/preflight");
    request.resume();
    response.setHeader("Content-Type", "application/json");
    response.end(
      JSON.stringify({
        engine: "powerpoint",
        ...requirements,
        sessionId: 1,
        signature: "Valid",
        signer: "Microsoft Corporation",
        fonts: requirements.fonts.map((font) => ({ ...font, scope: "user" })),
      }),
    );
  });
  server.listen(0, "127.0.0.1");
  await once(server, "listening");
  context.after(() => server.close());
  const address = server.address();
  assert.ok(address && typeof address === "object");
  const host = new EngineHost({ endpoint: `http://127.0.0.1:${address.port}` });
  context.after(() => host.dispose());
  await assert.rejects(host.preflight("powerpoint", requirements), (error) => {
    assert.ok(error instanceof EngineHostError);
    assert.equal(error.code, "font-scope");
    assert.match(error.message, /Example\.ttf/);
    assert.match(error.message, /user scope/);
    assert.match(error.message, /machine scope/);
    assert.deepEqual(error.details, {
      fileName: "Example.ttf",
      scope: "user",
    });
    return true;
  });
});

void test("preflight rejects a required font the host did not report", async (context) => {
  const font = { fileName: "Example.ttf", sha256: "a".repeat(64) };
  const requirements = {
    osVersion: "10.0.26200",
    version: "16.0.1.2",
    fonts: [font],
  };
  let missing = false;
  const host = await startPreflightHost(context, () => ({
    engine: "powerpoint",
    ...requirements,
    sessionId: 1,
    signature: "Valid",
    signer: "Microsoft Corporation",
    fonts: missing
      ? []
      : requirements.fonts.map((candidate) => ({
          ...candidate,
          scope: "machine",
        })),
  }));

  const report = await host.preflight("powerpoint", requirements);
  assert.deepEqual(report.fonts, [{ ...font, scope: "machine" }]);

  missing = true;
  await assert.rejects(host.preflight("powerpoint", requirements), (error) => {
    assert.ok(error instanceof EngineHostError);
    assert.equal(error.code, "font-mismatch");
    assert.deepEqual(error.details, { fileName: "Example.ttf" });
    return true;
  });
});

void test("preflight rejects a report that omits the font installation scope", async (context) => {
  const font = { fileName: "Example.ttf", sha256: "a".repeat(64) };
  const requirements = {
    osVersion: "10.0.26200",
    version: "16.0.1.2",
    fonts: [font],
  };
  let scope: "machine" | undefined = "machine";
  const host = await startPreflightHost(context, () => ({
    engine: "powerpoint",
    ...requirements,
    sessionId: 1,
    signature: "Valid",
    signer: "Microsoft Corporation",
    fonts: requirements.fonts.map((candidate) => ({
      ...candidate,
      ...(scope === undefined ? {} : { scope }),
    })),
  }));

  const report = await host.preflight("powerpoint", requirements);
  assert.deepEqual(report.fonts, [{ ...font, scope: "machine" }]);

  scope = undefined;
  await assert.rejects(host.preflight("powerpoint", requirements), (error) => {
    assert.ok(error instanceof EngineHostError);
    assert.equal(error.code, "protocol");
    assert.deepEqual(error.details, { fileName: "Example.ttf" });
    return true;
  });
});

void test("preflight rejects a font whose reported hash differs from the requirement", async (context) => {
  const font = { fileName: "Example.ttf", sha256: "a".repeat(64) };
  const requirements = {
    osVersion: "10.0.26200",
    version: "16.0.1.2",
    fonts: [font],
  };
  let sha256 = font.sha256;
  const host = await startPreflightHost(context, () => ({
    engine: "powerpoint",
    ...requirements,
    sessionId: 1,
    signature: "Valid",
    signer: "Microsoft Corporation",
    fonts: [{ fileName: font.fileName, sha256, scope: "machine" }],
  }));

  const report = await host.preflight("powerpoint", requirements);
  assert.deepEqual(report.fonts, [{ ...font, scope: "machine" }]);

  sha256 = "b".repeat(64);
  await assert.rejects(host.preflight("powerpoint", requirements), (error) => {
    assert.ok(error instanceof EngineHostError);
    assert.equal(error.code, "font-mismatch");
    assert.deepEqual(error.details, { fileName: "Example.ttf" });
    return true;
  });
});

void test("preflight accepts a machine font registered by an absolute path outside the font store", async (context) => {
  const { store, userStore, elsewhere } = await createFontFolders(context);
  const font = await createFontFile(elsewhere, "Example.ttf");
  const result = await verifyFonts(context, {
    store,
    userStore,
    machine: [font.path],
    user: [],
    requirements: {
      fonts: [{ fileName: "Example.ttf", sha256: font.sha256 }],
    },
  });
  if (result === undefined) return;
  assert.deepEqual(result, {
    ok: true,
    fonts: [{ fileName: "Example.ttf", sha256: font.sha256, scope: "machine" }],
  });
});

void test("preflight resolves a machine font file name through the Windows font store", async (context) => {
  const { store, userStore } = await createFontFolders(context);
  const font = await createFontFile(store, "Example.ttf");
  const result = await verifyFonts(context, {
    store,
    userStore,
    machine: ["Example.ttf"],
    user: [],
    requirements: {
      fonts: [{ fileName: "example.TTF", sha256: font.sha256 }],
    },
  });
  if (result === undefined) return;
  assert.deepEqual(result, {
    ok: true,
    fonts: [{ fileName: "example.TTF", sha256: font.sha256, scope: "machine" }],
  });
});

void test("preflight reports a font installed only for the current user at user scope", async (context) => {
  const { store, userStore } = await createFontFolders(context);
  const font = await createFontFile(userStore, "Example.ttf");
  const result = await verifyFonts(context, {
    store,
    userStore,
    machine: [],
    user: ["Example.ttf"],
    requirements: {
      fonts: [{ fileName: "Example.ttf", sha256: font.sha256 }],
    },
  });
  if (result === undefined) return;
  assert.deepEqual(result, {
    ok: true,
    fonts: [{ fileName: "Example.ttf", sha256: font.sha256, scope: "user" }],
  });
});

void test("preflight hashes every user font candidate and reports a matching one", async (context) => {
  const { store, userStore, elsewhere } = await createFontFolders(context);
  const first = await createFontFile(
    userStore,
    "Example.ttf",
    "stale user copy",
  );
  const matching = await createFontFile(
    elsewhere,
    "Example.ttf",
    "current user copy",
  );
  const request = {
    store,
    userStore,
    machine: [],
    user: ["Example.ttf", matching.path],
  };
  const result = await verifyFonts(context, {
    ...request,
    requirements: {
      fonts: [{ fileName: "Example.ttf", sha256: matching.sha256 }],
    },
  });
  if (result === undefined) return;
  assert.deepEqual(result, {
    ok: true,
    fonts: [
      { fileName: "Example.ttf", sha256: matching.sha256, scope: "user" },
    ],
  });

  const fallback = await verifyFonts(context, {
    ...request,
    requirements: {
      fonts: [{ fileName: "Example.ttf", sha256: "b".repeat(64) }],
    },
  });
  assert.deepEqual(fallback, {
    ok: true,
    fonts: [{ fileName: "Example.ttf", sha256: first.sha256, scope: "user" }],
  });
});

void test("preflight fails with font-missing when a registered machine font file is absent", async (context) => {
  const { store, userStore, elsewhere } = await createFontFolders(context);
  const result = await verifyFonts(context, {
    store,
    userStore,
    machine: ["Missing.ttf", join(elsewhere, "Missing.ttf")],
    user: [],
    requirements: {
      fonts: [{ fileName: "Missing.ttf", sha256: "a".repeat(64) }],
    },
  });
  if (result === undefined) return;
  assert.deepEqual(result, {
    ok: false,
    code: "font-missing",
    details: { fileName: "Missing.ttf" },
  });
});

void test("preflight rejects relative registered paths that contain directory separators", async (context) => {
  const { store, userStore } = await createFontFolders(context);
  const nested = join(store, "Sub");
  await mkdir(nested);
  const font = await createFontFile(nested, "Example.ttf");
  if (process.platform !== "win32") {
    // A backslash is a literal file name character on POSIX, so create the
    // file that an unsafe join would resolve and accept.
    await createFontFile(store, "Sub\\Example.ttf");
  }
  const result = await verifyFonts(context, {
    store,
    userStore,
    machine: ["Sub\\Example.ttf", "Sub/Example.ttf"],
    user: [],
    requirements: {
      fonts: [{ fileName: "Example.ttf", sha256: font.sha256 }],
    },
  });
  if (result === undefined) return;
  assert.deepEqual(result, {
    ok: false,
    code: "font-missing",
    details: { fileName: "Example.ttf" },
  });
});

void test("preflight accepts a machine font when any registered path matches the hash", async (context) => {
  const { store, userStore, elsewhere } = await createFontFolders(context);
  await createFontFile(store, "Example.ttf", "stale store copy");
  const font = await createFontFile(elsewhere, "Example.ttf", "current copy");
  const result = await verifyFonts(context, {
    store,
    userStore,
    machine: ["Example.ttf", font.path],
    user: [],
    requirements: {
      fonts: [{ fileName: "Example.ttf", sha256: font.sha256 }],
    },
  });
  if (result === undefined) return;
  assert.deepEqual(result, {
    ok: true,
    fonts: [{ fileName: "Example.ttf", sha256: font.sha256, scope: "machine" }],
  });
});

void test("preflight resolves registered font paths with explicit drive, UNC, and root boundaries", async (context) => {
  const { store, elsewhere } = await createFontFolders(context);
  const absolute = join(elsewhere, "Example.ttf");
  const cases = [
    { input: "Example.ttf", expected: join(store, "Example.ttf") },
    { input: absolute, expected: absolute },
    { input: `"${absolute}"`, expected: absolute },
    { input: `  "${absolute}"  `, expected: absolute },
    { input: "D:\\Fonts\\Example.ttf", expected: "D:\\Fonts\\Example.ttf" },
    {
      input: '"D:\\Fonts\\Example.ttf"',
      expected: "D:\\Fonts\\Example.ttf",
    },
    { input: "D:/Fonts/Example.ttf", expected: "D:/Fonts/Example.ttf" },
    {
      input: "\\\\server\\share\\Example.ttf",
      expected: "\\\\server\\share\\Example.ttf",
    },
    { input: "\\Fonts\\Example.ttf", expected: null },
    {
      input: "/Fonts/Example.ttf",
      // A POSIX root is absolute only when the resolver itself runs on POSIX;
      // Windows sees the same value as a drive-less root-relative path.
      expected: process.platform === "win32" ? null : "/Fonts/Example.ttf",
    },
    { input: "C:Fonts\\Example.ttf", expected: null },
    { input: "Sub\\Example.ttf", expected: null },
    { input: "Sub/Example.ttf", expected: null },
    { input: "..\\Example.ttf", expected: null },
    { input: "../Example.ttf", expected: null },
    { input: '""', expected: null },
  ] as const;
  const folder = await mkdtemp(join(tmpdir(), "engine-host-font-paths-"));
  context.after(() => rm(folder, { recursive: true, force: true }));
  const requestPath = join(folder, "request.json");
  await writeFile(
    requestPath,
    JSON.stringify({ store, inputs: cases.map(({ input }) => input) }),
  );
  const output = await runPowerShell(
    context,
    `
$ErrorActionPreference = 'Stop'
. ${quotePowerShell(preflightScript)}
$request = ConvertFrom-Json -InputObject ([IO.File]::ReadAllText(${quotePowerShell(requestPath)}))
$resolved = @(foreach ($inputPath in @($request.inputs)) {
    @{ input = $inputPath; path = Resolve-FontPath $inputPath ([string]$request.store) }
})
$resolved | ConvertTo-Json -Depth 4 -Compress
`,
  );
  if (output === undefined) return;
  const resolved = JSON.parse(output) as {
    input: string;
    path: string | null;
  }[];
  assert.deepEqual(
    resolved.map(({ input, path }) => ({ input, path })),
    cases.map(({ input, expected }) => ({ input, path: expected })),
  );
});

void test("preflight surfaces a missing font reported by the Windows daemon", async (context) => {
  const font = { fileName: "Missing.ttf", sha256: "a".repeat(64) };
  const requirements = {
    osVersion: "10.0.26200",
    version: "16.0.1.2",
    fonts: [font],
  };
  const server = createServer((request, response) => {
    assert.equal(request.url, "/preflight");
    request.resume();
    response.setHeader("Content-Type", "application/json");
    response.writeHead(422);
    response.end(
      JSON.stringify({
        code: "font-missing",
        message: "A required font is not installed.",
        details: { fileName: "Missing.ttf" },
      }),
    );
  });
  server.listen(0, "127.0.0.1");
  await once(server, "listening");
  context.after(() => server.close());
  const address = server.address();
  assert.ok(address && typeof address === "object");
  const host = new EngineHost({
    endpoint: `http://127.0.0.1:${address.port}`,
  });
  context.after(() => host.dispose());
  await assert.rejects(host.preflight("powerpoint", requirements), (error) => {
    assert.ok(error instanceof EngineHostError);
    assert.equal(error.code, "font-missing");
    assert.deepEqual(error.details, { fileName: "Missing.ttf" });
    return true;
  });
});

void test("exports native PNG bytes and rasterizes selected PDF pages at the requested size", async (context) => {
  const png = Buffer.from(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jf90AAAAASUVORK5CYII=",
    "base64",
  );
  const powerPoint = zipSync({ "1.png": png });
  const pdf = vectorPdf();
  const server = createServer(async (request, response) => {
    const url = new URL(request.url ?? "", "http://127.0.0.1");
    assert.equal(url.pathname, "/exportSlides");
    const chunks = [];
    for await (const chunk of request) chunks.push(chunk);
    assert.deepEqual(Buffer.concat(chunks), Buffer.from("test deck"));
    if (request.headers["x-pptx-engine"] === "powerpoint") {
      assert.equal(url.searchParams.get("width"), "1");
      assert.equal(url.searchParams.get("height"), "1");
      response.writeHead(200, { "Content-Type": "application/zip" });
      response.end(powerPoint);
    } else {
      assert.equal(url.searchParams.get("pages"), "2");
      response.writeHead(200, {
        "Content-Type": "application/pdf",
        "X-Pptx-Slide-Count": "2",
      });
      response.end(pdf);
    }
  });
  server.listen(0, "127.0.0.1");
  await once(server, "listening");
  context.after(() => server.close());
  const address = server.address();
  assert.ok(address && typeof address === "object");
  const host = new EngineHost({ endpoint: `http://127.0.0.1:${address.port}` });
  context.after(() => host.dispose());

  const pptx = Buffer.from("test deck");
  const native = await host.exportSlides("powerpoint", {
    pptx,
    width: 1,
    height: 1,
  });
  assert.deepEqual(
    native.slides.map(({ page, png }) => [page, Buffer.from(png)]),
    [[1, png]],
  );
  assert.match(native.exportDescription, /Slide.Export/);

  const rendered = await host.exportSlides("wps", {
    pptx,
    width: 127,
    height: 79,
    pages: [2],
  });
  assert.deepEqual(
    rendered.slides.map(({ page }) => page),
    [2],
  );
  const renderedPng = Buffer.from(rendered.slides[0]?.png ?? []);
  assert.equal(renderedPng.toString("ascii", 1, 4), "PNG");
  assert.equal(renderedPng.readUInt32BE(16), 127);
  assert.equal(renderedPng.readUInt32BE(20), 79);
  assert.equal(renderedPng[25], 2);
  assert.match(rendered.exportDescription, /MuPDF.js 1.28.6.*sRGB/);
});

function vectorPdf(): Buffer {
  const content = "1 0 0 rg 10 10 80 30 re f";
  const objects = [
    "<< /Type /Catalog /Pages 2 0 R >>",
    "<< /Type /Pages /MediaBox [11 17 111 67] /Count 2 /Kids [3 0 R 4 0 R] >>",
    "<< /Type /Page /Parent 2 0 R /Resources << >> >>",
    "<< /Type /Page /Parent 2 0 R /Resources << >> /Contents 5 0 R >>",
    `<< /Length ${content.length} >>\nstream\n${content}\nendstream`,
  ];
  let pdf = "%PDF-1.4\n";
  const xref = ["0000000000 65535 f "];
  for (const [index, object] of objects.entries()) {
    xref.push(`${String(pdf.length).padStart(10, "0")} 00000 n `);
    pdf += `${index + 1} 0 obj\n${object}\nendobj\n`;
  }
  return Buffer.from(
    `${pdf}xref\n0 ${xref.length}\n${xref.join("\n")}\ntrailer\n<< /Size ${xref.length} /Root 1 0 R >>\nstartxref\n${pdf.length}\n%%EOF\n`,
  );
}

void test("opens, observes, changes and saves a desktop session through the host", async (context) => {
  const pptx = Buffer.from("source pptx");
  const saved = Buffer.from("saved pptx");
  const png = Buffer.from("captured frame");
  const seen: string[] = [];
  const server = createServer(async (request, response) => {
    const url = new URL(request.url ?? "", "http://127.0.0.1");
    const chunks = [];
    for await (const chunk of request) chunks.push(chunk);
    const body = Buffer.concat(chunks);
    seen.push(url.pathname);
    assert.equal(request.headers["x-pptx-engine"], "wps");
    switch (url.pathname) {
      case "/open":
        assert.deepEqual(body, pptx);
        assert.equal(url.searchParams.get("visible"), "true");
        response.setHeader("Content-Type", "application/json");
        response.end(JSON.stringify({ sessionId: "deck", slideCount: 2 }));
        return;
      case "/saveAs":
        assert.deepEqual(JSON.parse(body.toString()), { sessionId: "deck" });
        response.writeHead(200, {
          "Content-Type":
            "application/vnd.openxmlformats-officedocument.presentationml.presentation",
        });
        response.end(saved);
        return;
      case "/captureWindow":
        assert.deepEqual(JSON.parse(body.toString()), { sessionId: "deck" });
        response.writeHead(200, { "Content-Type": "image/png" });
        response.end(png);
        return;
      case "/runSlideshow":
        assert.deepEqual(JSON.parse(body.toString()), {
          sessionId: "deck",
          steps: [{ action: "capture" }, { action: "next" }],
        });
        response.writeHead(200, { "Content-Type": "application/zip" });
        response.end(zipSync({ "1.png": png, "2.png": png }));
        return;
      case "/evalCom":
        assert.deepEqual(JSON.parse(body.toString()), {
          sessionId: "deck",
          expression: [{ get: "Slides" }, { get: "Count" }],
        });
        response.setHeader("Content-Type", "application/json");
        response.end(JSON.stringify({ value: 2 }));
        return;
      case "/close":
        assert.deepEqual(JSON.parse(body.toString()), { sessionId: "deck" });
        response.writeHead(
          seen.filter((operation) => operation === "/close").length === 1
            ? 204
            : 404,
        );
        response.end(
          seen.filter((operation) => operation === "/close").length === 1
            ? undefined
            : JSON.stringify({
                code: "session-not-found",
                message: "Session does not exist.",
              }),
        );
        return;
      default:
        assert.fail(`Unexpected route ${url.pathname}`);
    }
  });
  server.listen(0, "127.0.0.1");
  await once(server, "listening");
  context.after(() => server.close());
  const address = server.address();
  assert.ok(address && typeof address === "object");
  const host = new EngineHost({ endpoint: `http://127.0.0.1:${address.port}` });
  context.after(() => host.dispose());

  const { sessionId, slideCount } = await host.open("wps", { pptx });
  assert.equal(slideCount, 2);
  assert.deepEqual(Buffer.from(await host.saveAs("wps", sessionId)), saved);
  assert.deepEqual(
    Buffer.from(await host.captureWindow("wps", sessionId)),
    png,
  );
  assert.deepEqual(
    (
      await host.runSlideshow("wps", sessionId, [
        { action: "capture" },
        { action: "next" },
      ])
    ).map((frame) => Buffer.from(frame)),
    [png, png],
  );
  assert.equal(
    await host.evalCom("wps", sessionId, [{ get: "Slides" }, { get: "Count" }]),
    2,
  );
  await host.close("wps", sessionId);
  await assert.rejects(host.close("wps", sessionId), {
    code: "session-not-found",
  });
  assert.deepEqual(seen, [
    "/open",
    "/saveAs",
    "/captureWindow",
    "/runSlideshow",
    "/evalCom",
    "/close",
    "/close",
  ]);
});

void test("the CLI reports successful and blocked preflight as structured JSON", async (context) => {
  const expected = { osVersion: "10.0.26200", version: "16.0.1.2", fonts: [] };
  const server = createServer(async (request, response) => {
    assert.equal(request.url, "/preflight");
    const chunks = [];
    for await (const chunk of request) chunks.push(chunk);
    const { version } = JSON.parse(Buffer.concat(chunks).toString());
    response.setHeader("Content-Type", "application/json");
    if (version !== expected.version) {
      response.writeHead(422);
      response.end(
        JSON.stringify({
          code: "version-mismatch",
          message: "Unexpected version.",
        }),
      );
      return;
    }
    response.end(
      JSON.stringify({
        engine: "powerpoint",
        ...expected,
        sessionId: 1,
        signature: "Valid",
        signer: "Microsoft Corporation",
      }),
    );
  });
  server.listen(0, "127.0.0.1");
  await once(server, "listening");
  context.after(() => server.close());
  const address = server.address();
  assert.ok(address && typeof address === "object");
  const folder = await mkdtemp(join(tmpdir(), "engine-host-cli-"));
  context.after(() => rm(folder, { recursive: true, force: true }));
  const requirements = join(folder, "requirements.json");
  await writeFile(requirements, JSON.stringify(expected));
  const index = import.meta.resolve("@pptxbench/engine-host");
  const cli = fileURLToPath(
    new URL(index.endsWith(".ts") ? "cli.ts" : "cli.js", index),
  );
  const command = [
    ...process.execArgv,
    "--disable-warning=ExperimentalWarning",
    cli,
    "preflight",
    "powerpoint",
    "--endpoint",
    `http://127.0.0.1:${address.port}`,
    "--requirements",
    requirements,
  ];
  const run = promisify(execFile);
  const { stdout } = await run(process.execPath, command);
  assert.equal(JSON.parse(stdout).version, expected.version);

  await writeFile(
    requirements,
    JSON.stringify({ ...expected, version: "wrong" }),
  );
  await assert.rejects(run(process.execPath, command), (error) => {
    assert.ok(
      error &&
        typeof error === "object" &&
        "code" in error &&
        "stderr" in error,
    );
    assert.equal(error.code, 1);
    assert.equal(JSON.parse(String(error.stderr)).code, "version-mismatch");
    return true;
  });
});

void test("the CLI uses explicit SSH settings and retains defaults when the flags are omitted", async (context) => {
  const folder = await mkdtemp(join(tmpdir(), "engine-host-cli-ssh-"));
  context.after(() => rm(folder, { recursive: true, force: true }));
  const argumentsLog = join(folder, "arguments.json");
  await writeFile(
    join(folder, "ssh.cjs"),
    `require("node:fs").writeFileSync(${JSON.stringify(argumentsLog)}, JSON.stringify(process.argv.slice(2)));
process.exitCode = 23;
`,
  );
  const requirements = join(folder, "requirements.json");
  await writeFile(requirements, JSON.stringify({ fonts: [] }));
  const index = import.meta.resolve("@pptxbench/engine-host");
  const cli = fileURLToPath(
    new URL(index.endsWith(".ts") ? "cli.ts" : "cli.js", index),
  );
  const command = [
    ...process.execArgv,
    ...commandFixturesPreload,
    "--disable-warning=ExperimentalWarning",
    cli,
    "preflight",
    "powerpoint",
    "--endpoint",
    "ssh://account@example.test:2222",
    "--requirements",
    requirements,
  ];
  const env: NodeJS.ProcessEnv = {
    ...process.env,
    [commandFixturesVariable]: folder,
  };
  delete env.PPTX_ENGINE_SSH_KEY;
  delete env.PPTX_ENGINE_POWERPOINT_PORT;
  delete env.PPTX_ENGINE_WPS_PORT;
  const run = promisify(execFile);
  for (const [flags, key, ports] of [
    [[], undefined, [49321, 49322]],
    [
      [
        "--ssh-key",
        "/example/test-key",
        "--powerpoint-port",
        "51001",
        "--wps-port",
        "51002",
      ],
      "/example/test-key",
      [51001, 51002],
    ],
  ] as const) {
    await assert.rejects(
      run(process.execPath, [...command, ...flags], { env }),
      (error) => {
        assert.ok(error && typeof error === "object" && "stderr" in error);
        const { code, details } = JSON.parse(String(error.stderr));
        assert.equal(code, "ssh");
        assert.equal(details.code, 23);
        return true;
      },
    );
    const args: string[] = JSON.parse(await readFile(argumentsLog, "utf8"));
    assert.deepEqual(
      args.flatMap((arg, i) => (arg === "-i" ? [args[i + 1]] : [])),
      key === undefined ? [] : [key],
    );
    assert.deepEqual(
      args.flatMap((arg, i) =>
        arg === "-L" ? [Number(args[i + 1]?.split(":").at(-1))] : [],
      ),
      ports,
    );
  }
});

void test("shares one SSH connection across concurrent requests for both Windows engines", async (context) => {
  const expected = { osVersion: "10.0.26200", version: "16.0.1.2", fonts: [] };
  const server = createServer((request, response) => {
    request.resume();
    response.setHeader("Content-Type", "application/json");
    response.end(
      JSON.stringify({
        engine: request.headers["x-pptx-engine"],
        ...expected,
        sessionId: 1,
        signature: "Valid",
        signer: "Publisher",
      }),
    );
  });
  server.listen(0, "127.0.0.1");
  await once(server, "listening");
  const address = server.address();
  assert.ok(address && typeof address === "object");
  const folder = await mkdtemp(join(tmpdir(), "engine-host-ssh-"));
  context.after(async () => {
    server.closeAllConnections();
    server.close();
    await rm(folder, { recursive: true, force: true });
  });
  const executable = join(folder, "ssh.cjs");
  const invocations = join(folder, "invocations");
  await writeFile(
    executable,
    `const { appendFileSync } = require("node:fs");
const { connect, createServer } = require("node:net");
const args = process.argv.slice(2);
appendFileSync(${JSON.stringify(invocations)}, JSON.stringify(args) + "\\n");
for (let index = 0; index < args.length; index++) {
  if (args[index] !== "-L") continue;
  const [localHost, localPort, remoteHost, remotePort] = args[index + 1].split(":");
  createServer((client) => {
    const remote = connect(Number(remotePort), remoteHost);
    client.on("error", () => remote.destroy()).on("close", () => remote.destroy());
    remote.on("error", () => client.destroy()).on("close", () => client.destroy());
    client.pipe(remote).pipe(client);
  }).listen(Number(localPort), localHost);
}
`,
  );
  const originalStubs = process.env[commandFixturesVariable];
  process.env[commandFixturesVariable] = folder;
  context.after(() => {
    if (originalStubs === undefined)
      delete process.env[commandFixturesVariable];
    else process.env[commandFixturesVariable] = originalStubs;
  });
  const host = new EngineHost({
    endpoint: "ssh://account@example.test:2222",
    sshKey: "/example/test-key",
    ports: { powerpoint: address.port, wps: address.port },
  });
  context.after(() => host.dispose());
  const reports = await Promise.all([
    host.preflight("powerpoint", expected),
    host.preflight("wps", expected),
  ]);
  assert.deepEqual(
    reports.map(({ engine }) => engine),
    ["powerpoint", "wps"],
  );
  const lines = (await readFile(invocations, "utf8")).trim().split("\n");
  assert.equal(lines.length, 1);
  const args: string[] = JSON.parse(lines[0] ?? "");
  assert.equal(args.filter((arg) => arg === "-L").length, 2);
  assert.ok(args.includes("BatchMode=yes"));
  assert.ok(args.includes("2222"));
  assert.ok(args.includes("account"));
  assert.ok(args.includes("/example/test-key"));
  assert.ok(args.includes("example.test"));
});

void test("deploy explicitly sends both Windows task configurations and daemon assets", async (context) => {
  const folder = await mkdtemp(join(tmpdir(), "engine-host-deploy-"));
  context.after(() => rm(folder, { recursive: true, force: true }));
  const upload = join(folder, "upload.json");
  const executable = join(folder, "ssh.cjs");
  await writeFile(
    executable,
    `const args = process.argv.slice(2);
const command = Buffer.from(args.at(-1), "base64").toString("utf16le");
if (command.includes("GetTempPath")) process.stdout.write(${JSON.stringify("C:\\Example\\Temp\\\n")});
else if (command.includes("Remove-Item")) process.stdout.write(JSON.stringify({ engines: ["powerpoint", "wps"] }));
else process.exitCode = 1;
`,
  );
  await writeFile(
    join(folder, "scp.cjs"),
    `const { readFileSync, writeFileSync } = require("node:fs");
const args = process.argv.slice(2);
const payload = JSON.parse(readFileSync(args.at(-2), "utf8"));
writeFileSync(${JSON.stringify(upload)}, JSON.stringify({ args, payload }));
`,
  );
  const index = import.meta.resolve("@pptxbench/engine-host");
  const cli = fileURLToPath(
    new URL(index.endsWith(".ts") ? "cli.ts" : "cli.js", index),
  );
  const { stdout } = await promisify(execFile)(
    process.execPath,
    [
      ...process.execArgv,
      ...commandFixturesPreload,
      "--disable-warning=ExperimentalWarning",
      cli,
      "deploy",
      "--endpoint",
      "ssh://account@example.test",
      "--powerpoint-port",
      "52023",
      "--wps-port",
      "52024",
    ],
    { env: { ...process.env, [commandFixturesVariable]: folder } },
  );
  assert.deepEqual(JSON.parse(stdout), { engines: ["powerpoint", "wps"] });
  const { args, payload } = JSON.parse(await readFile(upload, "utf8"));
  assert.ok(args.at(-1).startsWith("example.test:C:/Example/Temp/"));
  assert.ok(args.includes("User=account"));
  assert.equal(payload.powerpointPort, 52023);
  assert.equal(payload.wpsPort, 52024);
  assert.ok(
    Buffer.from(String(payload.assets["daemon.ps1"]), "base64").length > 0,
  );
});
