import assert from "node:assert/strict";
import { execFile } from "node:child_process";
import { once } from "node:events";
import { mkdir, mkdtemp, readFile, rm, writeFile } from "node:fs/promises";
import { createServer } from "node:http";
import { createRequire, syncBuiltinESMExports } from "node:module";
import { tmpdir } from "node:os";
import { join } from "node:path";
import test from "node:test";
import { fileURLToPath } from "node:url";
import { promisify } from "node:util";

import {
  diffPptxArchives,
  diffXmlParts,
  resavePptxDirectory,
} from "@pptxbench/engine-host";
import { zipSync } from "fflate";

const encoder = new TextEncoder();
const nodeRequire = createRequire(import.meta.url);

void test("normalized XML ignores attribute order, namespace prefixes, and formatting whitespace", () => {
  const before = encoder.encode(
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" mc:Ignorable="p14 mc" first="1" second="2">
  <p:cSld>
    <a:t>Hello</a:t>
  </p:cSld>
</p:sld>`,
  );
  const after = encoder.encode(
    `<q:sld second="2" first="1" xmlns:q="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:b="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:x14="http://schemas.microsoft.com/office/powerpoint/2010/main" mc:Ignorable="mc x14"><q:cSld><b:t>Hello</b:t></q:cSld></q:sld>`,
  );
  assert.deepEqual(diffXmlParts(before, after), []);
});

void test("unordered OPC declarations compare by identity rather than document order", () => {
  const before = encoder.encode(
    `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Override PartName="/a.xml" ContentType="a"/><Override PartName="/b.xml" ContentType="b"/><Default Extension="xml" ContentType="x"/></Types>`,
  );
  const after = encoder.encode(
    `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="x"/><Override PartName="/b.xml" ContentType="b"/><Override PartName="/a.xml" ContentType="a"/></Types>`,
  );
  assert.deepEqual(diffXmlParts(before, after), []);
});

void test("XML differences report removed, added, and rewritten elements and attributes", () => {
  const before = encoder.encode(
    `<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld name="old" keep="1"><p:sp id="1"/><p:drop/><p:payload>before</p:payload></p:cSld></p:sld>`,
  );
  const after = encoder.encode(
    `<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld name="new" keep="1" extra="2"><p:sp id="1"/><p:add/><p:payload>after</p:payload></p:cSld></p:sld>`,
  );
  assert.deepEqual(diffXmlParts(before, after), [
    {
      type: "added",
      kind: "attribute",
      path: "/p:sld/p:cSld",
      attribute: "extra",
      after: "2",
    },
    {
      type: "changed",
      kind: "attribute",
      path: "/p:sld/p:cSld",
      attribute: "name",
      before: "old",
      after: "new",
    },
    {
      type: "added",
      kind: "element",
      path: "/p:sld/p:cSld/p:add",
      name: "p:add",
    },
    {
      type: "removed",
      kind: "element",
      path: "/p:sld/p:cSld/p:drop",
      name: "p:drop",
    },
    {
      type: "changed",
      kind: "text",
      path: "/p:sld/p:cSld/p:payload",
      before: "before",
      after: "after",
    },
  ]);
});

void test("removed attributes use resaved paths while removed elements use source paths", () => {
  const before = encoder.encode(
    `<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:sp id="1" gone="yes"/><p:sp id="2"/></p:cSld></p:sld>`,
  );
  const after = encoder.encode(
    `<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:sp id="1"/></p:cSld></p:sld>`,
  );
  assert.deepEqual(diffXmlParts(before, after), [
    {
      type: "removed",
      kind: "attribute",
      // The remaining element is the only one in the resaved tree.
      path: "/p:sld/p:cSld/p:sp",
      attribute: "gone",
      before: "yes",
    },
    {
      type: "removed",
      kind: "element",
      // The removed element exists only in the source tree, where it is second.
      path: "/p:sld/p:cSld/p:sp[2]",
      name: "p:sp",
    },
  ]);
});

void test("an unreadable source file is reported without stopping the remaining presentations", async (context) => {
  const valid = zipSync({ "ppt/presentation.xml": encoder.encode("<p/>") });
  const folder = await mkdtemp(join(tmpdir(), "engine-host-resave-"));
  context.after(() => rm(folder, { recursive: true, force: true }));
  const input = join(folder, "input");
  await mkdir(input);
  await writeFile(join(input, "blocked.pptx"), valid);
  await writeFile(join(input, "valid.pptx"), valid);

  const fileSystem = nodeRequire("node:fs/promises") as {
    readFile: typeof import("node:fs/promises").readFile;
  };
  const originalReadFile = fileSystem.readFile;
  fileSystem.readFile = ((...args: unknown[]) => {
    if (String(args[0]).endsWith("blocked.pptx")) {
      return Promise.reject(
        Object.assign(new Error("EACCES: permission denied"), {
          code: "EACCES",
        }),
      );
    }
    return Reflect.apply(originalReadFile, fileSystem, args);
  }) as typeof originalReadFile;
  syncBuiltinESMExports();
  context.after(() => {
    fileSystem.readFile = originalReadFile;
    syncBuiltinESMExports();
  });

  const resaved: Uint8Array[] = [];
  const report = await resavePptxDirectory(
    {
      async open(engine, { pptx }) {
        assert.equal(engine, "powerpoint");
        resaved.push(pptx);
        return { sessionId: `session-${resaved.length}` };
      },
      async saveAs() {
        return valid;
      },
      async close() {},
    },
    "powerpoint",
    input,
  );

  assert.deepEqual(
    report.files.map(({ file }) => file),
    ["blocked.pptx", "valid.pptx"],
  );
  assert.equal(report.files[0]?.sourceBytes, 0);
  assert.equal(report.files[0]?.resavedBytes, null);
  assert.match(report.files[0]?.error?.message ?? "", /EACCES/);
  assert.equal(report.files[1]?.error, undefined);
  assert.equal(report.files[1]?.sourceBytes, valid.length);
  assert.equal(report.files[1]?.resavedBytes, valid.length);
  assert.equal(report.summary.failures, 1);
  assert.deepEqual(
    resaved.map((bytes) => Buffer.from(bytes)),
    [Buffer.from(valid)],
  );
});

void test("archive differences report added and removed parts without listing identical XML", () => {
  const slide = `<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>`;
  const before = zipSync({
    "docProps/thumbnail.jpeg": Uint8Array.of(1),
    "ppt/slides/slide1.xml": encoder.encode(slide),
  });
  const after = zipSync({
    "ppt/media/image1.png": Uint8Array.of(2),
    "ppt/slides/slide1.xml": encoder.encode(slide),
  });
  assert.deepEqual(diffPptxArchives(before, after), {
    parts: [
      { part: "docProps/thumbnail.jpeg", status: "removed" },
      { part: "ppt/media/image1.png", status: "added" },
    ],
    summary: { parts: 3, addedParts: 1, removedParts: 1, changedParts: 0 },
  });
});

void test("the CLI reports each presentation and saves the structured diff", async (context) => {
  const sourceA = zipSync({
    "ppt/slides/slide1.xml": encoder.encode(
      `<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:sp id="1"/></p:cSld></p:sld>`,
    ),
  });
  const savedA = zipSync({
    "docProps/thumbnail.jpeg": Uint8Array.of(3),
    "ppt/slides/slide1.xml": encoder.encode(
      `<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:sp id="2"/></p:cSld></p:sld>`,
    ),
  });
  const sourceB = zipSync({
    "ppt/slides/slide1.xml": encoder.encode(
      `<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>`,
    ),
  });
  const opened: string[] = [];
  let session = 0;
  const server = createServer(async (request, response) => {
    const url = new URL(request.url ?? "", "http://127.0.0.1");
    const chunks = [];
    for await (const chunk of request) chunks.push(chunk);
    const body = Buffer.concat(chunks);
    assert.equal(request.headers["x-pptx-engine"], "powerpoint");
    switch (url.pathname) {
      case "/open":
        session += 1;
        opened.push(url.searchParams.get("visible") ?? "");
        response.setHeader("Content-Type", "application/json");
        response.end(
          JSON.stringify({ sessionId: `s${session}`, slideCount: 1 }),
        );
        return;
      case "/saveAs": {
        const { sessionId } = JSON.parse(body.toString()) as {
          sessionId: string;
        };
        response.writeHead(200, {
          "Content-Type":
            "application/vnd.openxmlformats-officedocument.presentationml.presentation",
        });
        response.end(sessionId === "s1" ? savedA : sourceB);
        return;
      }
      case "/close":
        response.writeHead(204);
        response.end();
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

  const folder = await mkdtemp(join(tmpdir(), "engine-host-resave-"));
  context.after(() => rm(folder, { recursive: true, force: true }));
  const input = join(folder, "input");
  await mkdir(join(input, "nested"), { recursive: true });
  await writeFile(join(input, "a.pptx"), sourceA);
  await writeFile(join(input, "nested", "deck.pptx"), sourceB);
  const output = join(folder, "report.json");

  const index = import.meta.resolve("@pptxbench/engine-host");
  const cli = fileURLToPath(
    new URL(index.endsWith(".ts") ? "cli.ts" : "cli.js", index),
  );
  await promisify(execFile)(process.execPath, [
    ...process.execArgv,
    "--disable-warning=ExperimentalWarning",
    cli,
    "resaveDiff",
    "powerpoint",
    "--endpoint",
    `http://127.0.0.1:${address.port}`,
    "--input",
    input,
    "--output",
    output,
  ]);

  assert.deepEqual(opened, ["false", "false"]);
  assert.deepEqual(JSON.parse(await readFile(output, "utf8")), {
    engine: "powerpoint",
    input,
    files: [
      {
        file: "a.pptx",
        sourceBytes: sourceA.length,
        resavedBytes: savedA.length,
        parts: [
          { part: "docProps/thumbnail.jpeg", status: "added" },
          {
            part: "ppt/slides/slide1.xml",
            status: "changed",
            differences: [
              {
                type: "changed",
                kind: "attribute",
                path: "/p:sld/p:cSld/p:sp",
                attribute: "id",
                before: "1",
                after: "2",
              },
            ],
          },
        ],
      },
      {
        file: "nested/deck.pptx",
        sourceBytes: sourceB.length,
        resavedBytes: sourceB.length,
        parts: [],
      },
    ],
    summary: {
      files: 2,
      failures: 0,
      parts: 3,
      addedParts: 1,
      removedParts: 0,
      changedParts: 1,
      added: 0,
      removed: 0,
      changed: 1,
    },
  });
});

void test("the CLI requires an input directory and reports per-file failures", async (context) => {
  const server = createServer(async (request, response) => {
    const chunks = [];
    for await (const chunk of request) chunks.push(chunk);
    const url = new URL(request.url ?? "", "http://127.0.0.1");
    switch (url.pathname) {
      case "/open":
        response.setHeader("Content-Type", "application/json");
        response.end(JSON.stringify({ sessionId: "s1", slideCount: 1 }));
        return;
      case "/saveAs":
        response.writeHead(200, {
          "Content-Type":
            "application/vnd.openxmlformats-officedocument.presentationml.presentation",
        });
        response.end(
          zipSync({ "ppt/presentation.xml": encoder.encode("<p/>") }),
        );
        return;
      case "/close":
        response.writeHead(204);
        response.end();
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

  const folder = await mkdtemp(join(tmpdir(), "engine-host-resave-"));
  context.after(() => rm(folder, { recursive: true, force: true }));
  const input = join(folder, "input");
  await mkdir(input);
  await writeFile(join(input, "broken.pptx"), "not a zip");
  await writeFile(
    join(input, "valid.pptx"),
    zipSync({ "ppt/presentation.xml": encoder.encode("<p/>") }),
  );
  const output = join(folder, "report.json");
  const index = import.meta.resolve("@pptxbench/engine-host");
  const cli = fileURLToPath(
    new URL(index.endsWith(".ts") ? "cli.ts" : "cli.js", index),
  );
  const command = [
    ...process.execArgv,
    "--disable-warning=ExperimentalWarning",
    cli,
    "resaveDiff",
    "powerpoint",
    "--endpoint",
    `http://127.0.0.1:${address.port}`,
  ];
  const run = promisify(execFile);
  await assert.rejects(run(process.execPath, command), (error) => {
    assert.ok(
      error &&
        typeof error === "object" &&
        "code" in error &&
        "stderr" in error,
    );
    assert.equal(error.code, 1);
    assert.equal(JSON.parse(String(error.stderr)).code, "usage");
    return true;
  });

  await assert.rejects(
    run(process.execPath, [...command, "--input", input, "--output", output]),
    (error) => {
      assert.ok(
        error &&
          typeof error === "object" &&
          "code" in error &&
          "stderr" in error,
      );
      assert.equal(error.code, 1);
      assert.equal(String(error.stderr), "");
      return true;
    },
  );
  const report = JSON.parse(await readFile(output, "utf8"));
  assert.equal(report.files.length, 2);
  assert.deepEqual(
    report.files.map((file: { file: string }) => file.file),
    ["broken.pptx", "valid.pptx"],
  );
  assert.equal(report.files[0].error.code, "invalid-pptx");
  assert.equal(report.summary.failures, 1);
  assert.equal(report.files[1].parts.length, 0);
});
