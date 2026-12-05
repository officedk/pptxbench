import assert from "node:assert/strict";
import { spawnSync } from "node:child_process";
import { cp, mkdir, mkdtemp, rm, stat, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import path from "node:path";
import { test } from "node:test";
import { fileURLToPath } from "node:url";
import { crc32, deflateSync } from "node:zlib";

const replayScript = fileURLToPath(
  new URL("../scripts/replay.ts", import.meta.url),
);
const packScript = fileURLToPath(
  new URL("../scripts/pack-snapshot.ts", import.meta.url),
);
const suites = ["render-consistency", "roundtrip-fidelity", "workflow-perf"];

/** Encode a complete static PNG without an image dependency. */
function png(size: number, shade: number): Buffer {
  const header = Buffer.alloc(13);
  header.writeUInt32BE(size, 0);
  header.writeUInt32BE(size, 4);
  header[8] = 8;
  header[9] = 2;
  const raw = Buffer.alloc((size * 3 + 1) * size);
  for (let row = 0; row < size; row++) {
    const offset = row * (size * 3 + 1);
    for (let column = 0; column < size; column++) {
      raw[offset + 1 + column * 3] = shade;
      raw[offset + 2 + column * 3] = shade;
      raw[offset + 3 + column * 3] = shade;
    }
  }
  const chunk = (type: string, data: Buffer) => {
    const body = Buffer.concat([Buffer.from(type, "ascii"), data]);
    const length = Buffer.alloc(4);
    length.writeUInt32BE(data.length, 0);
    const checksum = Buffer.alloc(4);
    checksum.writeUInt32BE(crc32(body), 0);
    return Buffer.concat([length, body, checksum]);
  };
  return Buffer.concat([
    Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]),
    chunk("IHDR", header),
    chunk("IDAT", deflateSync(raw)),
    chunk("IEND", Buffer.alloc(0)),
  ]);
}

function workflowManifest(size: number) {
  const run = {
    totalNs: 1_000_000,
    phases: {
      generate: 400_000,
      validate: 100_000,
      render: 400_000,
      inspect: 100_000,
    },
    peakRssBytes: 1_000_000,
    artifacts: {
      slideCount: 1,
      pages: [{ page: 1, width: size, height: size }],
    },
  };
  return {
    case: "Agent workflow",
    environment: {
      cpu: "Example processor",
      logicalCores: 4,
      memoryBytes: 8_000_000_000,
      os: "Example operating system",
      kernel: "6.1.0",
      toolVersions: { node: "26.13.1" },
    },
    baseline: { group: "skill", mode: "cold" },
    groups: {
      skill: {
        name: "Skill",
        version: "1",
        modes: { cold: { warmupRuns: 0, sampleRuns: 1 } },
      },
      sdk: {
        name: "SDK",
        version: "1",
        modes: { cold: { warmupRuns: 0, sampleRuns: 1 } },
      },
    },
    tracks: {
      "create-and-qa": {
        name: "Create and QA",
        workloads: {
          brief: {
            name: "Brief",
            slideCount: 1,
            renderedPages: [1],
            size: { width: size, height: size },
            dpi: 150,
            groups: {
              skill: { cold: [run] },
              sdk: { cold: [run] },
            },
          },
        },
      },
    },
  };
}

/** Write a snapshot that follows the published directory contract. */
async function writeSnapshot(root: string): Promise<void> {
  const size = 2;
  const white = png(size, 255);
  const black = png(size, 0);

  const render = path.join(root, "render-consistency", "cases", "sample-a");
  await mkdir(path.join(render, "renders", "a"), { recursive: true });
  await mkdir(path.join(render, "renders", "b"), { recursive: true });
  await writeFile(path.join(render, "source.pptx"), "source");
  await writeFile(
    path.join(render, "case.json"),
    JSON.stringify({
      case: "Render sample",
      size: { width: size, height: size },
      pages: [1],
      groups: {
        a: { name: "A", version: "1" },
        b: { name: "B", version: "1" },
      },
    }),
  );
  await writeFile(path.join(render, "renders", "a", "1.png"), white);
  await writeFile(path.join(render, "renders", "b", "1.png"), black);

  const roundtrip = path.join(root, "roundtrip-fidelity", "cases", "sample-a");
  await mkdir(path.join(roundtrip, "candidates", "copy"), { recursive: true });
  await mkdir(path.join(roundtrip, "renders", "source"), { recursive: true });
  await mkdir(path.join(roundtrip, "renders", "copy"), { recursive: true });
  await writeFile(path.join(roundtrip, "source.pptx"), "source");
  await writeFile(
    path.join(roundtrip, "candidates", "copy", "rebuilt.pptx"),
    "copy",
  );
  await writeFile(
    path.join(roundtrip, "case.json"),
    JSON.stringify({
      case: "Round trip sample",
      size: { width: size, height: size },
      pages: [1],
      referenceEngine: { name: "PowerPoint", version: "16", note: "Export" },
      groups: { copy: { name: "Copy", version: "1", note: "Resaved" } },
    }),
  );
  await writeFile(path.join(roundtrip, "renders", "source", "1.png"), white);
  await writeFile(path.join(roundtrip, "renders", "copy", "1.png"), black);

  const workflow = path.join(root, "workflow-perf", "cases", "agent-workflow");
  await mkdir(workflow, { recursive: true });
  await writeFile(
    path.join(workflow, "case.json"),
    JSON.stringify(workflowManifest(size)),
  );
}

function run(script: string, ...args: string[]) {
  return spawnSync(process.execPath, [script, ...args], { encoding: "utf8" });
}

void test("replays an external snapshot and packs both snapshot archives", async (t) => {
  const root = await mkdtemp(path.join(tmpdir(), "pptxbench-snapshot-"));
  t.after(() => rm(root, { recursive: true, force: true }));
  const snapshot = path.join(root, "snapshot");
  await writeSnapshot(snapshot);

  const output = path.join(root, "reports");
  const replayed = run(replayScript, snapshot, output, "--check");
  assert.equal(replayed.status, 0, replayed.stderr);
  for (const suite of suites)
    assert.ok((await stat(path.join(output, suite))).isDirectory());

  const archives = path.join(root, "archives");
  const packed = run(packScript, snapshot, archives);
  assert.equal(packed.status, 0, packed.stderr);
  for (const name of ["pptxbench-inputs.tar.gz", "pptxbench-reports.tar.gz"])
    assert.ok((await stat(path.join(archives, name))).size > 0);

  const unpacked = path.join(root, "unpacked");
  await mkdir(unpacked, { recursive: true });
  const extracted = spawnSync(
    "tar",
    ["-xzf", path.join(archives, "pptxbench-inputs.tar.gz"), "-C", unpacked],
    { encoding: "utf8" },
  );
  assert.equal(extracted.status, 0, extracted.stderr);
  const verified = run(
    replayScript,
    unpacked,
    path.join(root, "unpacked-reports"),
    "--check",
  );
  assert.equal(verified.status, 0, verified.stderr);
});

void test("rejects a recomputation that differs from the shipped reference outputs", async (t) => {
  const root = await mkdtemp(path.join(tmpdir(), "pptxbench-reference-"));
  t.after(() => rm(root, { recursive: true, force: true }));
  const snapshot = path.join(root, "snapshot");
  await writeSnapshot(snapshot);

  const output = path.join(root, "reports");
  const replayed = run(replayScript, snapshot, output);
  assert.equal(replayed.status, 0, replayed.stderr);
  const reference = path.join(snapshot, "reports", "render-consistency");
  await cp(path.join(output, "render-consistency"), reference, {
    recursive: true,
  });

  const verified = run(
    replayScript,
    snapshot,
    path.join(root, "second"),
    "--check",
  );
  assert.equal(verified.status, 0, verified.stderr);

  await writeFile(path.join(reference, "report.json"), "{}\n");
  const rejected = run(
    replayScript,
    snapshot,
    path.join(root, "third"),
    "--check",
  );
  assert.equal(rejected.status, 1, rejected.stdout);
  assert.match(rejected.stderr, /differs from the reference outputs/u);
});
