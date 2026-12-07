import assert from "node:assert/strict";
import { spawnSync } from "node:child_process";
import { createHash } from "node:crypto";
import {
  chmod,
  cp,
  mkdir,
  mkdtemp,
  readdir,
  readFile,
  rm,
  stat,
  writeFile,
} from "node:fs/promises";
import { tmpdir } from "node:os";
import path from "node:path";
import { test } from "node:test";
import { fileURLToPath } from "node:url";
import { crc32, deflateSync, gzipSync } from "node:zlib";

const replayScript = fileURLToPath(
  new URL("../scripts/replay.ts", import.meta.url),
);
const packScript = fileURLToPath(
  new URL("../scripts/pack-snapshot.ts", import.meta.url),
);
const releaseScript = fileURLToPath(
  new URL("../scripts/release-snapshot.ts", import.meta.url),
);
const suites = ["render-consistency", "roundtrip-fidelity", "workflow-perf"];

function pngChunk(type: string, data: Buffer): Buffer {
  const body = Buffer.concat([Buffer.from(type, "ascii"), data]);
  const length = Buffer.alloc(4);
  length.writeUInt32BE(data.length, 0);
  const checksum = Buffer.alloc(4);
  checksum.writeUInt32BE(crc32(body), 0);
  return Buffer.concat([length, body, checksum]);
}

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
  return Buffer.concat([
    Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]),
    pngChunk("IHDR", header),
    pngChunk("IDAT", deflateSync(raw)),
    pngChunk("IEND", Buffer.alloc(0)),
  ]);
}

function workflowManifest(size: number, sdkVersion = "0.3.1") {
  const runSample = {
    totalNs: 1_000_000,
    phases: {
      generate: 400_000,
      validate: 100_000,
      render: 400_000,
      inspect: 100_000,
    },
    peakRssBytes: 1_048_576,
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
      toolVersions: { node: "26.13.1", pptxdk: sdkVersion },
    },
    baseline: { group: "skill", mode: "cold" },
    groups: {
      skill: {
        name: "Skill",
        version: "1",
        modes: { cold: { warmupRuns: 0, sampleRuns: 1 } },
      },
      "pptxdk-cli": {
        name: "pptxdk CLI",
        version: sdkVersion,
        modes: { cold: { warmupRuns: 0, sampleRuns: 1 } },
      },
      "pptxdk-sdk": {
        name: "pptxdk SDK",
        version: sdkVersion,
        modes: {
          cold: { warmupRuns: 0, sampleRuns: 1 },
          warm: { warmupRuns: 1, sampleRuns: 1 },
        },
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
              skill: { cold: [runSample] },
              "pptxdk-cli": { cold: [runSample] },
              "pptxdk-sdk": {
                cold: [runSample],
                warm: [runSample],
              },
            },
          },
        },
      },
    },
  };
}

/** Write a synthetic snapshot that follows the published directory contract. */
async function writeSnapshot(
  root: string,
  sdkVersion = "0.3.1",
): Promise<void> {
  const size = 2;
  const white = png(size, 255);
  const black = png(size, 0);

  const render = path.join(root, "render-consistency", "cases", "sample-a");
  await mkdir(path.join(render, "renders", "powerpoint"), { recursive: true });
  await mkdir(path.join(render, "renders", "pptxdk"), { recursive: true });
  await writeFile(path.join(render, "source.pptx"), "source");
  await writeFile(
    path.join(render, "case.json"),
    JSON.stringify({
      case: "Render sample",
      size: { width: size, height: size },
      pages: [1],
      groups: {
        powerpoint: { name: "PowerPoint", version: "16" },
        pptxdk: { name: "pptxdk", version: sdkVersion },
      },
    }),
  );
  await writeFile(path.join(render, "renders", "powerpoint", "1.png"), white);
  await writeFile(path.join(render, "renders", "pptxdk", "1.png"), black);

  const roundtrip = path.join(root, "roundtrip-fidelity", "cases", "sample-a");
  await mkdir(path.join(roundtrip, "candidates", "pptxdk"), {
    recursive: true,
  });
  await mkdir(path.join(roundtrip, "renders", "source"), { recursive: true });
  await mkdir(path.join(roundtrip, "renders", "pptxdk"), { recursive: true });
  await writeFile(path.join(roundtrip, "source.pptx"), "source");
  await writeFile(
    path.join(roundtrip, "candidates", "pptxdk", "rebuilt.pptx"),
    "copy",
  );
  await writeFile(
    path.join(roundtrip, "case.json"),
    JSON.stringify({
      case: "Round trip sample",
      size: { width: size, height: size },
      pages: [1],
      referenceEngine: { name: "PowerPoint", version: "16", note: "Export" },
      groups: {
        pptxdk: { name: "pptxdk", version: sdkVersion, note: "Round trip" },
      },
    }),
  );
  await writeFile(path.join(roundtrip, "renders", "source", "1.png"), white);
  await writeFile(path.join(roundtrip, "renders", "pptxdk", "1.png"), black);

  const workflow = path.join(root, "workflow-perf", "cases", "agent-workflow");
  await mkdir(workflow, { recursive: true });
  await writeFile(
    path.join(workflow, "case.json"),
    JSON.stringify(workflowManifest(size, sdkVersion)),
  );
}

/** Pack a minimal npm-style tarball using system tar so archive parsing is tested independently. */
async function createTarball(
  root: string,
  fileName: string,
  manifest: Record<string, unknown>,
): Promise<string> {
  const staging = path.join(root, `tgz-${fileName}`);
  await mkdir(path.join(staging, "package"), { recursive: true });
  await writeFile(
    path.join(staging, "package", "package.json"),
    JSON.stringify(manifest) + "\n",
  );
  const archive = path.join(root, fileName);
  const packed = spawnSync("tar", ["-czf", archive, "-C", staging, "package"], {
    encoding: "utf8",
  });
  assert.equal(packed.status, 0, packed.stderr);
  return archive;
}

/** Build a minimal tar block for testing PAX multibyte headers and GNU longlinks. */
function rawTarHeader(name: string, size: number, typeFlag: string): Buffer {
  const header = Buffer.alloc(512);
  header.write(name, 0, 100, "utf8");
  header.write("0000644\0", 100, 8, "utf8");
  header.write("0000000\0", 108, 8, "utf8");
  header.write("0000000\0", 116, 8, "utf8");
  header.write(size.toString(8).padStart(11, "0") + "\0", 124, 12, "utf8");
  header.write("00000000000\0", 136, 12, "utf8");
  header.write("        ", 148, 8, "utf8");
  header.write(typeFlag, 156, 1, "utf8");
  header.write("ustar\0", 257, 6, "utf8");
  header.write("00", 263, 2, "utf8");
  let sum = 0;
  for (const byte of header) sum += byte;
  header.write(sum.toString(8).padStart(6, "0") + "\0 ", 148, 8, "utf8");
  return header;
}

function padTar(data: Buffer): Buffer {
  const padded = Math.ceil(data.length / 512) * 512;
  const out = Buffer.alloc(padded);
  data.copy(out);
  return out;
}

function paxRecord(key: string, value: string): Buffer {
  const tail = Buffer.from(` ${key}=${value}\n`, "utf8");
  let digits = 1;
  while (String(digits + tail.length).length !== digits) {
    digits = String(digits + tail.length).length;
  }
  return Buffer.concat([
    Buffer.from(String(digits + tail.length), "ascii"),
    tail,
  ]);
}

function run(
  script: string,
  args: readonly string[],
  options?: { readonly cwd?: string; readonly env?: NodeJS.ProcessEnv },
) {
  return spawnSync(process.execPath, ["--conditions=source", script, ...args], {
    encoding: "utf8",
    ...options,
  });
}

function runCli(script: string, ...args: string[]) {
  return run(script, args);
}

function git(cwd: string, ...args: string[]): string {
  const result = spawnSync("git", args, { cwd, encoding: "utf8" });
  assert.equal(
    result.status,
    0,
    `git ${args.join(" ")} failed:\n${result.stderr}`,
  );
  return result.stdout.trim();
}

/** Create a clean local Git repo pushed to a bare origin remote and a stub gh executable on PATH. */
async function createReleaseFixture(root: string) {
  const bare = path.join(root, "origin.git");
  const repo = path.join(root, "repo");
  const bin = path.join(root, "bin");
  const log = path.join(root, "gh-calls.jsonl");
  await mkdir(bare, { recursive: true });
  await mkdir(repo, { recursive: true });
  await mkdir(bin, { recursive: true });

  git(bare, "init", "--bare");
  git(repo, "init");
  git(repo, "config", "user.name", "Test User");
  git(repo, "config", "user.email", "test@example.com");
  await writeFile(path.join(repo, "README.md"), "# test\n");
  git(repo, "add", "README.md");
  git(repo, "commit", "-m", "initial");
  git(repo, "remote", "add", "origin", bare);
  git(repo, "push", "-u", "origin", "HEAD");
  const head = git(repo, "rev-parse", "HEAD");

  const ghPath = path.join(bin, "gh");
  await writeFile(
    ghPath,
    [
      `#!${process.execPath}`,
      'import { appendFileSync } from "node:fs";',
      `appendFileSync(${JSON.stringify(log)}, JSON.stringify(process.argv.slice(2)) + "\\n");`,
    ].join("\n") + "\n",
  );
  await chmod(ghPath, 0o755);

  const env: NodeJS.ProcessEnv = {
    ...process.env,
    PATH: `${bin}${path.delimiter}${process.env.PATH ?? ""}`,
  };
  return { bare, repo, log, head, env };
}

void test("replays an external snapshot, supports single-suite filtering, and verifies optional --pptxdk", async (t) => {
  const root = await mkdtemp(path.join(tmpdir(), "pptxbench-replay-"));
  t.after(() => rm(root, { recursive: true, force: true }));
  const snapshot = path.join(root, "snapshot");
  await writeSnapshot(snapshot);

  const output = path.join(root, "reports");
  const replayed = runCli(replayScript, snapshot, output, "--check");
  assert.equal(replayed.status, 0, replayed.stderr);
  for (const suite of suites)
    assert.ok((await stat(path.join(output, suite))).isDirectory());

  const singleOutput = path.join(root, "single-reports");
  const single = runCli(
    replayScript,
    snapshot,
    singleOutput,
    "--suite",
    "render-consistency",
    "--check",
  );
  assert.equal(single.status, 0, single.stderr);
  assert.ok(
    (await stat(path.join(singleOutput, "render-consistency"))).isDirectory(),
  );
  await assert.rejects(stat(path.join(singleOutput, "roundtrip-fidelity")), {
    code: "ENOENT",
  });
  await assert.rejects(stat(path.join(singleOutput, "workflow-perf")), {
    code: "ENOENT",
  });

  const badSuite = runCli(replayScript, snapshot, "--suite", "unknown-suite");
  assert.equal(badSuite.status, 2, badSuite.stdout);
  assert.match(badSuite.stderr, /unknown-suite/u);

  const goodSdk = await createTarball(root, "good.tgz", {
    name: "@officedk/pptxdk",
    version: "0.3.1",
  });
  const okSdk = runCli(
    replayScript,
    snapshot,
    path.join(root, "sdk-checked"),
    "--pptxdk",
    goodSdk,
    "--check",
  );
  assert.equal(okSdk.status, 0, okSdk.stderr);

  const wrongSdk = await createTarball(root, "wrong.tgz", {
    name: "@officedk/pptxdk",
    version: "0.9.9",
  });
  const badSdk = runCli(
    replayScript,
    snapshot,
    path.join(root, "sdk-rejected"),
    "--pptxdk",
    wrongSdk,
  );
  assert.equal(badSdk.status, 1, badSdk.stdout);
  assert.match(badSdk.stderr, /0\.9\.9[\s\S]*0\.3\.1/u);

  const manifestBytes = Buffer.from(
    JSON.stringify({ name: "@officedk/pptxdk", version: "0.3.1" }) + "\n",
  );
  const paxPayload = Buffer.concat([
    paxRecord("uname", "开发者"),
    paxRecord("path", "package/package.json"),
  ]);
  const paxTar = path.join(root, "pax-utf8.tgz");
  await writeFile(
    paxTar,
    gzipSync(
      Buffer.concat([
        rawTarHeader("PaxHeader", paxPayload.length, "x"),
        padTar(paxPayload),
        rawTarHeader("placeholder", manifestBytes.length, "0"),
        padTar(manifestBytes),
        Buffer.alloc(1024),
      ]),
    ),
  );
  const paxOk = runCli(
    replayScript,
    snapshot,
    path.join(root, "pax-checked"),
    "--suite",
    "render-consistency",
    "--pptxdk",
    paxTar,
  );
  assert.equal(paxOk.status, 0, paxOk.stderr);

  const longName = Buffer.from("package/package.json\0", "utf8");
  const gnuLongTar = path.join(root, "gnu-longlink.tgz");
  await writeFile(
    gnuLongTar,
    gzipSync(
      Buffer.concat([
        rawTarHeader("././@LongLink", longName.length, "L"),
        padTar(longName),
        rawTarHeader("truncated", manifestBytes.length, "0"),
        padTar(manifestBytes),
        Buffer.alloc(1024),
      ]),
    ),
  );
  const gnuOk = runCli(
    replayScript,
    snapshot,
    path.join(root, "gnu-checked"),
    "--suite",
    "render-consistency",
    "--pptxdk",
    gnuLongTar,
  );
  assert.equal(gnuOk.status, 0, gnuOk.stderr);
});

void test("rejects a recomputation that differs from the shipped reference outputs", async (t) => {
  const root = await mkdtemp(path.join(tmpdir(), "pptxbench-reference-"));
  t.after(() => rm(root, { recursive: true, force: true }));
  const snapshot = path.join(root, "snapshot");
  await writeSnapshot(snapshot);

  const output = path.join(root, "reports");
  const replayed = runCli(replayScript, snapshot, output);
  assert.equal(replayed.status, 0, replayed.stderr);
  const reference = path.join(snapshot, "reports", "render-consistency");
  await cp(path.join(output, "render-consistency"), reference, {
    recursive: true,
  });

  const verified = runCli(
    replayScript,
    snapshot,
    path.join(root, "second"),
    "--check",
  );
  assert.equal(verified.status, 0, verified.stderr);

  await writeFile(path.join(reference, "report.json"), "{}\n");
  const rejected = runCli(
    replayScript,
    snapshot,
    path.join(root, "third"),
    "--check",
  );
  assert.equal(rejected.status, 1, rejected.stdout);
  assert.match(rejected.stderr, /differs from the reference outputs/u);
});

void test("packs a self-contained four-asset release bundle with SHA256SUMS and pure-table RELEASE.md", async (t) => {
  const root = await mkdtemp(path.join(tmpdir(), "pptxbench-pack-"));
  t.after(() => rm(root, { recursive: true, force: true }));
  const snapshot = path.join(root, "snapshot");
  await writeSnapshot(snapshot, "0.3.1");
  const sdk = await createTarball(root, "officedk-pptxdk-0.3.1.tgz", {
    name: "@officedk/pptxdk",
    version: "0.3.1",
  });
  const sdkBytes = await readFile(sdk);
  const sdkSha = createHash("sha256").update(sdkBytes).digest("hex");

  const bundle = path.join(root, "bundle");
  const packed = runCli(
    packScript,
    snapshot,
    "--pptxdk",
    sdk,
    "--tag",
    "snapshot-20261207",
    "--pptxdk-commit",
    "ef0a0ad3",
    "--out-dir",
    bundle,
  );
  assert.equal(packed.status, 0, packed.stderr);

  const files = (await readdir(bundle)).toSorted();
  assert.deepEqual(files, [
    "RELEASE.md",
    "SHA256SUMS",
    "pptxbench-inputs.tar.gz",
    "pptxbench-reports.tar.gz",
    "pptxdk.tgz",
  ]);
  assert.deepEqual(await readFile(path.join(bundle, "pptxdk.tgz")), sdkBytes);

  const checksums = await readFile(path.join(bundle, "SHA256SUMS"), "utf8");
  assert.deepEqual(
    checksums
      .trim()
      .split("\n")
      .map((line) => line.split("  ")[1]),
    ["pptxbench-inputs.tar.gz", "pptxbench-reports.tar.gz", "pptxdk.tgz"],
  );
  const shaCheck = spawnSync("sha256sum", ["-c", "SHA256SUMS"], {
    cwd: bundle,
    encoding: "utf8",
  });
  assert.equal(shaCheck.status, 0, shaCheck.stderr);

  const notes = await readFile(path.join(bundle, "RELEASE.md"), "utf8");
  assert.match(notes, /^# snapshot-20261207$/mu);
  assert.ok(notes.includes("@officedk/pptxdk"));
  assert.ok(notes.includes("0.3.1"));
  assert.ok(notes.includes("ef0a0ad3"));
  assert.ok(notes.includes(sdkSha));
  assert.match(notes, /## Render consistency/u);
  assert.match(notes, /powerpoint × pptxdk/u);
  assert.match(notes, /## Round-trip fidelity/u);
  assert.match(notes, /## Workflow performance/u);
  assert.match(notes, /Create and QA/u);
  assert.match(notes, /gh release download snapshot-20261207/u);
  assert.match(notes, /sha256sum -c SHA256SUMS/u);
  assert.match(notes, /pnpm replay \.\/ --pptxdk \.\/pptxdk\.tgz --check/u);
  assert.doesNotMatch(notes, /!\[/u);
  assert.doesNotMatch(notes, /\]\([^)]+\.(?:md|json|svg|png)\)/u);

  const unpacked = path.join(root, "unpacked");
  await mkdir(unpacked, { recursive: true });
  for (const name of ["pptxbench-inputs.tar.gz", "pptxbench-reports.tar.gz"]) {
    const extracted = spawnSync(
      "tar",
      ["-xzf", path.join(bundle, name), "-C", unpacked],
      {
        encoding: "utf8",
      },
    );
    assert.equal(extracted.status, 0, extracted.stderr);
  }
  await cp(path.join(bundle, "pptxdk.tgz"), path.join(unpacked, "pptxdk.tgz"));
  const verified = runCli(
    replayScript,
    unpacked,
    path.join(root, "replayed"),
    "--pptxdk",
    path.join(unpacked, "pptxdk.tgz"),
    "--check",
  );
  assert.equal(verified.status, 0, verified.stderr);

  // Re-packing the exact same snapshot into the same bundle directory succeeds idempotently.
  const repacked = runCli(
    packScript,
    snapshot,
    "--pptxdk",
    sdk,
    "--tag",
    "snapshot-20261207",
    "--pptxdk-commit",
    "ef0a0ad3",
    "--out-dir",
    bundle,
  );
  assert.equal(repacked.status, 0, repacked.stderr);
});

void test("snapshot:pack rejects invalid tags, mismatched SDK tarballs, and tampered reference reports without partial output", async (t) => {
  const root = await mkdtemp(path.join(tmpdir(), "pptxbench-pack-invalid-"));
  t.after(() => rm(root, { recursive: true, force: true }));
  const snapshot = path.join(root, "snapshot");
  await writeSnapshot(snapshot, "0.3.1");

  const validSdk = await createTarball(root, "valid.tgz", {
    name: "@officedk/pptxdk",
    version: "0.3.1",
  });
  const wrongNameSdk = await createTarball(root, "other-pkg.tgz", {
    name: "@other/pkg",
    version: "0.3.1",
  });
  const wrongVersionSdk = await createTarball(root, "wrong-ver.tgz", {
    name: "@officedk/pptxdk",
    version: "0.4.0",
  });

  const badTagOut = path.join(root, "out-bad-tag");
  const badTag = runCli(
    packScript,
    snapshot,
    "--pptxdk",
    validSdk,
    "--tag",
    "snapshot-20261207-0",
    "--out-dir",
    badTagOut,
  );
  assert.equal(badTag.status, 2, badTag.stdout);
  await assert.rejects(stat(badTagOut), { code: "ENOENT" });

  const badCommitOut = path.join(root, "out-bad-commit");
  const badCommit = runCli(
    packScript,
    snapshot,
    "--pptxdk",
    validSdk,
    "--tag",
    "snapshot-20261207",
    "--pptxdk-commit",
    "not-hex!",
    "--out-dir",
    badCommitOut,
  );
  assert.equal(badCommit.status, 2, badCommit.stdout);
  await assert.rejects(stat(badCommitOut), { code: "ENOENT" });

  const wrongNameOut = path.join(root, "out-wrong-name");
  const wrongName = runCli(
    packScript,
    snapshot,
    "--pptxdk",
    wrongNameSdk,
    "--tag",
    "snapshot-20261207",
    "--out-dir",
    wrongNameOut,
  );
  assert.equal(wrongName.status, 1, wrongName.stdout);
  assert.match(wrongName.stderr, /@officedk\/pptxdk/u);
  await assert.rejects(stat(wrongNameOut), { code: "ENOENT" });

  const wrongVersionOut = path.join(root, "out-wrong-version");
  const wrongVersion = runCli(
    packScript,
    snapshot,
    "--pptxdk",
    wrongVersionSdk,
    "--tag",
    "snapshot-20261207",
    "--out-dir",
    wrongVersionOut,
  );
  assert.equal(wrongVersion.status, 1, wrongVersion.stdout);
  assert.match(wrongVersion.stderr, /0\.4\.0[\s\S]*0\.3\.1/u);
  await assert.rejects(stat(wrongVersionOut), { code: "ENOENT" });

  await mkdir(path.join(snapshot, "reports", "render-consistency"), {
    recursive: true,
  });
  await writeFile(
    path.join(snapshot, "reports", "render-consistency", "report.json"),
    "{}\n",
  );
  const tamperedOut = path.join(root, "out-tampered");
  const tampered = runCli(
    packScript,
    snapshot,
    "--pptxdk",
    validSdk,
    "--tag",
    "snapshot-20261207",
    "--out-dir",
    tamperedOut,
  );
  assert.equal(tampered.status, 1, tampered.stdout);
  assert.match(tampered.stderr, /differs from the reference outputs/u);
  await assert.rejects(stat(tamperedOut), { code: "ENOENT" });

  // Missing required pptxdk-cli group in workflow-perf must fail even when pptxdk-sdk is present.
  const missingCliSnapshot = path.join(root, "snapshot-missing-cli");
  await writeSnapshot(missingCliSnapshot, "0.3.1");
  const workflowCasePath = path.join(
    missingCliSnapshot,
    "workflow-perf",
    "cases",
    "agent-workflow",
    "case.json",
  );
  const wf = workflowManifest(2, "0.3.1");
  const { "pptxdk-cli": _droppedGroup, ...remainingGroups } = wf.groups;
  const { "pptxdk-cli": _droppedRuns, ...remainingRuns } =
    wf.tracks["create-and-qa"].workloads.brief.groups;
  await writeFile(
    workflowCasePath,
    JSON.stringify({
      ...wf,
      groups: remainingGroups,
      tracks: {
        "create-and-qa": {
          ...wf.tracks["create-and-qa"],
          workloads: {
            brief: {
              ...wf.tracks["create-and-qa"].workloads.brief,
              groups: remainingRuns,
            },
          },
        },
      },
    }),
  );
  const missingCliOut = path.join(root, "out-missing-cli");
  const missingCli = runCli(
    packScript,
    missingCliSnapshot,
    "--pptxdk",
    validSdk,
    "--tag",
    "snapshot-20261207",
    "--out-dir",
    missingCliOut,
  );
  assert.equal(missingCli.status, 1, missingCli.stdout);
  assert.match(missingCli.stderr, /missing groups\.pptxdk-cli/u);
  await assert.rejects(stat(missingCliOut), { code: "ENOENT" });

  // Renaming pptxdk to pptxdk-dev in render-consistency must fail because groups.pptxdk is required.
  const renamedGroupSnapshot = path.join(root, "snapshot-renamed-group");
  await writeSnapshot(renamedGroupSnapshot, "0.3.1");
  await writeFile(
    path.join(
      renamedGroupSnapshot,
      "render-consistency",
      "cases",
      "sample-a",
      "case.json",
    ),
    JSON.stringify({
      case: "Render sample",
      size: { width: 2, height: 2 },
      pages: [1],
      groups: {
        powerpoint: { name: "PowerPoint", version: "16" },
        "pptxdk-dev": { name: "pptxdk", version: "0.3.1" },
      },
    }),
  );
  const renamedOut = path.join(root, "out-renamed-group");
  const renamed = runCli(
    packScript,
    renamedGroupSnapshot,
    "--pptxdk",
    validSdk,
    "--tag",
    "snapshot-20261207",
    "--out-dir",
    renamedOut,
  );
  assert.equal(renamed.status, 1, renamed.stdout);
  assert.match(renamed.stderr, /missing groups\.pptxdk/u);
  await assert.rejects(stat(renamedOut), { code: "ENOENT" });

  // Non-destructive output guards: reject overlapping snapshot dir, SDK parent dir, and occupied destinations.
  const freshSnapshot = path.join(root, "snapshot-safe-guards");
  await writeSnapshot(freshSnapshot, "0.3.1");

  const overlapSnapshot = runCli(
    packScript,
    freshSnapshot,
    "--pptxdk",
    validSdk,
    "--tag",
    "snapshot-20261207",
    "--out-dir",
    freshSnapshot,
  );
  assert.equal(overlapSnapshot.status, 1, overlapSnapshot.stdout);
  assert.match(
    overlapSnapshot.stderr,
    /must not equal or contain the snapshot/u,
  );
  assert.ok(
    (await stat(path.join(freshSnapshot, "render-consistency"))).isDirectory(),
  );

  const sdkDir = path.join(root, "sdk-dir");
  await mkdir(sdkDir, { recursive: true });
  const isolatedSdk = await createTarball(sdkDir, "isolated.tgz", {
    name: "@officedk/pptxdk",
    version: "0.3.1",
  });
  const overlapSdkDir = runCli(
    packScript,
    freshSnapshot,
    "--pptxdk",
    isolatedSdk,
    "--tag",
    "snapshot-20261207",
    "--out-dir",
    sdkDir,
  );
  assert.equal(overlapSdkDir.status, 1, overlapSdkDir.stdout);
  assert.match(
    overlapSdkDir.stderr,
    /must not contain the source SDK tarball/u,
  );
  assert.ok((await stat(isolatedSdk)).isFile());

  const occupied = path.join(root, "occupied-dir");
  await mkdir(occupied, { recursive: true });
  await writeFile(path.join(occupied, "keep.txt"), "do not delete\n");
  const occupiedResult = runCli(
    packScript,
    freshSnapshot,
    "--pptxdk",
    validSdk,
    "--tag",
    "snapshot-20261207",
    "--out-dir",
    occupied,
  );
  assert.equal(occupiedResult.status, 1, occupiedResult.stdout);
  assert.match(occupiedResult.stderr, /Destination contains different files/u);
  assert.equal(
    await readFile(path.join(occupied, "keep.txt"), "utf8"),
    "do not delete\n",
  );
});

void test("snapshot:release verifies bundle integrity and pushed clean Git state before invoking gh", async (t) => {
  const root = await mkdtemp(path.join(tmpdir(), "pptxbench-release-"));
  t.after(() => rm(root, { recursive: true, force: true }));
  const snapshot = path.join(root, "snapshot");
  await writeSnapshot(snapshot, "0.3.1");
  const sdk = await createTarball(root, "officedk-pptxdk-0.3.1.tgz", {
    name: "@officedk/pptxdk",
    version: "0.3.1",
  });
  const bundle = path.join(root, "bundle");
  const packed = runCli(
    packScript,
    snapshot,
    "--pptxdk",
    sdk,
    "--tag",
    "snapshot-20261207",
    "--out-dir",
    bundle,
  );
  assert.equal(packed.status, 0, packed.stderr);

  const fixture = await createReleaseFixture(root);

  const normal = run(releaseScript, [bundle, "--tag", "snapshot-20261207"], {
    cwd: fixture.repo,
    env: fixture.env,
  });
  assert.equal(normal.status, 0, normal.stderr);

  const prerelease = run(
    releaseScript,
    [bundle, "--tag", "snapshot-20261207", "--prerelease"],
    { cwd: fixture.repo, env: fixture.env },
  );
  assert.equal(prerelease.status, 0, prerelease.stderr);

  const calls = (await readFile(fixture.log, "utf8"))
    .trim()
    .split("\n")
    .map((line) => JSON.parse(line) as unknown);
  assert.deepEqual(calls[0], [
    "release",
    "create",
    "snapshot-20261207",
    "--target",
    fixture.head,
    "--title",
    "snapshot-20261207",
    "--notes-file",
    path.join(bundle, "RELEASE.md"),
    path.join(bundle, "pptxbench-inputs.tar.gz"),
    path.join(bundle, "pptxbench-reports.tar.gz"),
    path.join(bundle, "pptxdk.tgz"),
    path.join(bundle, "SHA256SUMS"),
  ]);
  assert.deepEqual(calls[1], [
    "release",
    "create",
    "snapshot-20261207",
    "--target",
    fixture.head,
    "--title",
    "snapshot-20261207",
    "--notes-file",
    path.join(bundle, "RELEASE.md"),
    "--prerelease",
    path.join(bundle, "pptxbench-inputs.tar.gz"),
    path.join(bundle, "pptxbench-reports.tar.gz"),
    path.join(bundle, "pptxdk.tgz"),
    path.join(bundle, "SHA256SUMS"),
  ]);
});

void test("snapshot:release fails closed before invoking gh on bundle, Git state, or existing tag violations", async (t) => {
  const root = await mkdtemp(path.join(tmpdir(), "pptxbench-release-guard-"));
  t.after(() => rm(root, { recursive: true, force: true }));
  const snapshot = path.join(root, "snapshot");
  await writeSnapshot(snapshot, "0.3.1");
  const sdk = await createTarball(root, "officedk-pptxdk-0.3.1.tgz", {
    name: "@officedk/pptxdk",
    version: "0.3.1",
  });
  const bundle = path.join(root, "bundle");
  const packed = runCli(
    packScript,
    snapshot,
    "--pptxdk",
    sdk,
    "--tag",
    "snapshot-20261207",
    "--out-dir",
    bundle,
  );
  assert.equal(packed.status, 0, packed.stderr);

  const fixture = await createReleaseFixture(root);

  // 1. Mismatched --tag vs RELEASE.md
  const wrongTag = run(releaseScript, [bundle, "--tag", "snapshot-20261208"], {
    cwd: fixture.repo,
    env: fixture.env,
  });
  assert.equal(wrongTag.status, 1, wrongTag.stdout);
  assert.match(wrongTag.stderr, /RELEASE\.md/u);

  // 2. Tampered asset failing SHA256SUMS
  const tamperedBundle = path.join(root, "tampered-bundle");
  await cp(bundle, tamperedBundle, { recursive: true });
  await writeFile(path.join(tamperedBundle, "pptxdk.tgz"), "corrupted");
  const badSha = run(
    releaseScript,
    [tamperedBundle, "--tag", "snapshot-20261207"],
    { cwd: fixture.repo, env: fixture.env },
  );
  assert.equal(badSha.status, 1, badSha.stdout);
  assert.match(badSha.stderr, /SHA-256 mismatch/u);

  // 3. Missing asset
  const missingBundle = path.join(root, "missing-bundle");
  await cp(bundle, missingBundle, { recursive: true });
  await rm(path.join(missingBundle, "pptxdk.tgz"));
  const missingAsset = run(
    releaseScript,
    [missingBundle, "--tag", "snapshot-20261207"],
    { cwd: fixture.repo, env: fixture.env },
  );
  assert.equal(missingAsset.status, 1, missingAsset.stdout);
  assert.match(missingAsset.stderr, /Missing release asset/u);

  // 4. Dirty working tree (untracked file)
  await writeFile(path.join(fixture.repo, "untracked.txt"), "dirty\n");
  const dirty = run(releaseScript, [bundle, "--tag", "snapshot-20261207"], {
    cwd: fixture.repo,
    env: fixture.env,
  });
  assert.equal(dirty.status, 1, dirty.stdout);
  assert.match(dirty.stderr, /clean/iu);
  await rm(path.join(fixture.repo, "untracked.txt"));

  // 5. Unpushed HEAD commit
  await writeFile(path.join(fixture.repo, "README.md"), "# updated\n");
  git(fixture.repo, "add", "README.md");
  git(fixture.repo, "commit", "-m", "local only");
  const unpushed = run(releaseScript, [bundle, "--tag", "snapshot-20261207"], {
    cwd: fixture.repo,
    env: fixture.env,
  });
  assert.equal(unpushed.status, 1, unpushed.stdout);
  assert.match(unpushed.stderr, /origin/u);
  git(fixture.repo, "push", "origin", "HEAD");

  // 6. Existing local tag
  git(fixture.repo, "tag", "snapshot-20261207");
  const localTag = run(releaseScript, [bundle, "--tag", "snapshot-20261207"], {
    cwd: fixture.repo,
    env: fixture.env,
  });
  assert.equal(localTag.status, 1, localTag.stdout);
  assert.match(localTag.stderr, /already exists locally/u);

  // 7. Existing remote tag only
  git(fixture.repo, "push", "origin", "snapshot-20261207");
  git(fixture.repo, "tag", "-d", "snapshot-20261207");
  const remoteTag = run(releaseScript, [bundle, "--tag", "snapshot-20261207"], {
    cwd: fixture.repo,
    env: fixture.env,
  });
  assert.equal(remoteTag.status, 1, remoteTag.stdout);
  assert.match(remoteTag.stderr, /already exists on origin/u);

  // 8. Zero-byte asset with matching empty SHA-256 must be rejected.
  const emptyAssetBundle = path.join(root, "empty-asset-bundle");
  await cp(bundle, emptyAssetBundle, { recursive: true });
  await writeFile(path.join(emptyAssetBundle, "pptxdk.tgz"), Buffer.alloc(0));
  const emptySha = createHash("sha256").update(Buffer.alloc(0)).digest("hex");
  const updatedChecksums = (
    await readFile(path.join(emptyAssetBundle, "SHA256SUMS"), "utf8")
  ).replace(/^[0-9a-f]{64}  pptxdk\.tgz$/mu, `${emptySha}  pptxdk.tgz`);
  await writeFile(path.join(emptyAssetBundle, "SHA256SUMS"), updatedChecksums);
  const emptyAsset = run(
    releaseScript,
    [emptyAssetBundle, "--tag", "snapshot-20261207", "--verify-only"],
    { cwd: root, env: fixture.env },
  );
  assert.equal(emptyAsset.status, 1, emptyAsset.stdout);
  assert.match(emptyAsset.stderr, /Empty release asset pptxdk\.tgz/u);

  // 9. RELEASE.md with matching heading but stale tag reference in body must be rejected.
  const staleTagBundle = path.join(root, "stale-tag-bundle");
  await cp(bundle, staleTagBundle, { recursive: true });
  const staleNotes = (
    await readFile(path.join(staleTagBundle, "RELEASE.md"), "utf8")
  ).replace(
    "gh release download snapshot-20261207",
    "gh release download snapshot-20261206",
  );
  await writeFile(path.join(staleTagBundle, "RELEASE.md"), staleNotes);
  const staleTag = run(
    releaseScript,
    [staleTagBundle, "--tag", "snapshot-20261207", "--verify-only"],
    { cwd: root, env: fixture.env },
  );
  assert.equal(staleTag.status, 1, staleTag.stdout);
  assert.match(staleTag.stderr, /snapshot-20261207/u);

  // 10. Invalid calendar date tag rejected by shared --verify-only entrypoint.
  const badDateTag = run(
    releaseScript,
    [bundle, "--tag", "snapshot-20260230", "--verify-only"],
    { cwd: root, env: fixture.env },
  );
  assert.equal(badDateTag.status, 2, badDateTag.stdout);

  // 11. Valid --verify-only succeeds outside any git repo without invoking gh.
  const verifyOnly = run(
    releaseScript,
    [bundle, "--tag", "snapshot-20261207", "--verify-only"],
    { cwd: root, env: fixture.env },
  );
  assert.equal(verifyOnly.status, 0, verifyOnly.stderr);

  // Confirm gh was never invoked across any guard failure or --verify-only run.
  await assert.rejects(stat(fixture.log), { code: "ENOENT" });
});
