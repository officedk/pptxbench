import assert from "node:assert/strict";
import { execFile } from "node:child_process";
import { mkdtemp, readdir, readFile, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import test, { type TestContext } from "node:test";
import { fileURLToPath } from "node:url";
import { promisify } from "node:util";

import { PDFDocument } from "mupdf";

import {
  commandFixturesPreload,
  commandFixturesVariable,
} from "./command-fixtures.ts";

void test("exports selected LibreOffice slides from vector PDF at the requested size", async (context) => {
  const { folder, run } = await mockSoffice(
    context,
    `assert.equal(readFileSync(input, "utf8"), "deck to export");
assert.equal(format.split(":", 2).join(":"), "pdf:impress_pdf_Export");
assert.equal(JSON.parse(format.slice("pdf:impress_pdf_Export:".length)).ExportHiddenSlides.value, "true");
copyFileSync(join(__dirname, "fixture.pdf"), destination(".pdf"));`,
  );
  const input = join(folder, "original.pptx");
  const output = join(folder, "slides");
  await writeFile(input, "deck to export");
  const document = new PDFDocument();
  for (const color of ["1 0 0", "0 1 0", "0 0 1"]) {
    const page = document.addPage(
      [11, 17, 111, 67],
      0,
      {},
      `${color} rg 11 17 100 50 re f`,
    );
    document.insertPage(-1, page);
  }
  const pdf = document.saveToBuffer("");
  try {
    await writeFile(join(folder, "fixture.pdf"), pdf.asUint8Array());
  } finally {
    pdf.destroy();
    document.destroy();
  }

  const { stdout } = await run([
    "exportSlides",
    "libreoffice",
    "--input",
    input,
    "--output",
    output,
    "--width",
    "127",
    "--height",
    "79",
    "--pages",
    "3,1",
  ]);
  const result = JSON.parse(stdout);
  assert.deepEqual(result.pages, [3, 1]);
  assert.match(
    result.exportDescription,
    /LibreOffice.*MuPDF\.js 1\.28\.6.*sRGB/,
  );
  const slides = await Promise.all(
    [3, 1].map((page) => readFile(join(output, `${page}.png`))),
  );
  for (const png of slides) {
    assert.equal(png.readBigUInt64BE(0), 0x89504e470d0a1a0an);
    assert.equal(png.readUInt32BE(16), 127);
    assert.equal(png.readUInt32BE(20), 79);
    assert.equal(png[25], 2);
  }
  assert.notDeepEqual(slides[0], slides[1]);
});

void test("resaves concurrent LibreOffice presentations with isolated profiles", async (context) => {
  const { folder, run } = await mockSoffice(
    context,
    `assert.equal(format, "pptx:Impress MS PowerPoint 2007 XML");
mkdirSync(profile);
assert.notEqual(input, destination(".pptx"));
writeFileSync(destination(".pptx"), "resaved " + readFileSync(input, "utf8"));`,
  );
  const files = ["alpha", "beta"].map((deck) => ({
    deck,
    input: join(folder, `${deck}.pptx`),
    output: join(folder, `${deck}-rebuilt.pptx`),
  }));
  await Promise.all(files.map(({ deck, input }) => writeFile(input, deck)));
  await Promise.all(
    files.map(({ input, output }) =>
      run(["saveAs", "libreoffice", "--input", input, "--output", output]),
    ),
  );
  for (const { deck, input, output } of files) {
    assert.equal(await readFile(input, "utf8"), deck);
    assert.equal(await readFile(output, "utf8"), `resaved ${deck}`);
  }
  assert.deepEqual((await readdir(folder)).sort(), [
    "alpha-rebuilt.pptx",
    "alpha.pptx",
    "beta-rebuilt.pptx",
    "beta.pptx",
    "soffice.cjs",
  ]);
});

void test("reports a conversion failure when LibreOffice exits without writing a document", async (context) => {
  const { folder, run } = await mockSoffice(
    context,
    `mkdirSync(profile);
process.stderr.write("Error: source file could not be loaded");`,
  );
  const input = join(folder, "original.pptx");
  const output = join(folder, "rebuilt.pptx");
  await writeFile(input, "corrupt deck");
  await assert.rejects(
    run(["saveAs", "libreoffice", "--input", input, "--output", output]),
    (error: unknown) => {
      assert.ok(error instanceof Error && "code" in error && "stderr" in error);
      assert.equal(error.code, 1);
      const result = JSON.parse(String(error.stderr));
      assert.equal(result.code, "libreoffice-conversion");
      assert.equal(
        result.details.diagnostics,
        "Error: source file could not be loaded",
      );
      return true;
    },
  );
  assert.deepEqual((await readdir(folder)).sort(), [
    "original.pptx",
    "soffice.cjs",
  ]);
});

async function mockSoffice(context: TestContext, body: string) {
  const folder = await mkdtemp(join(tmpdir(), "engine-host soffice #"));
  context.after(() => rm(folder, { recursive: true, force: true }));
  await writeFile(
    join(folder, "soffice.cjs"),
    `const assert = require("node:assert/strict");
const { copyFileSync, mkdirSync, readFileSync, writeFileSync } = require("node:fs");
const { basename, join } = require("node:path");
const { fileURLToPath } = require("node:url");
const args = process.argv.slice(2);
assert.ok(args.includes("--headless"));
const profile = fileURLToPath(args.find((arg) => arg.startsWith("-env:UserInstallation=")).split("=")[1]);
const format = args[args.indexOf("--convert-to") + 1];
const output = args[args.indexOf("--outdir") + 1];
const input = args.at(-1);
const destination = (extension) => join(output, basename(input, ".pptx") + extension);
${body}
`,
  );
  const index = import.meta.resolve("@pptxbench/engine-host");
  const cli = fileURLToPath(
    new URL(index.endsWith(".ts") ? "cli.ts" : "cli.js", index),
  );
  const exec = promisify(execFile);
  return {
    folder,
    run: (args: string[]) =>
      exec(
        process.execPath,
        [
          ...process.execArgv,
          ...commandFixturesPreload,
          "--disable-warning=ExperimentalWarning",
          cli,
          ...args,
        ],
        {
          env: {
            ...process.env,
            [commandFixturesVariable]: folder,
          },
        },
      ),
  };
}
