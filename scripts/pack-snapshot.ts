import {
  lstat,
  mkdir,
  mkdtemp,
  readdir,
  readFile,
  realpath,
  rename,
  rm,
  rmdir,
  writeFile,
} from "node:fs/promises";
import { tmpdir } from "node:os";
import path from "node:path";
import { parseArgs } from "node:util";

import {
  checksumsFileName,
  formatChecksums,
  inputsArchiveName,
  isValidCommitSha,
  isValidSnapshotTag,
  releaseNotesFileName,
  reportsArchiveName,
  sdkTarballName,
} from "./release-bundle.ts";
import { renderReleaseNotes } from "./release-notes.ts";
import {
  readEntries,
  readSdkTarball,
  resolveSuiteInputs,
  scoreSuites,
  sha256Hex,
  verifyDeterministicReplay,
  verifySdkMatchesInputs,
  type SuiteInput,
} from "./snapshot.ts";
import { createArchive, type ArchiveEntry } from "./tar.ts";

const usage =
  "Usage: pnpm snapshot:pack <snapshot-dir> --pptxdk <tarball.tgz> --tag <snapshot-YYYYMMDD[-N]> [--pptxdk-commit <sha>] [--out-dir <dir>]\n";

/** List a directory tree in a stable order for a reproducible archive. */
async function collectEntries(
  root: string,
  prefix: string,
): Promise<ArchiveEntry[]> {
  return (await readEntries(root)).map((entry) => ({
    path: prefix + "/" + entry.path,
    ...(entry.content === undefined ? {} : { content: entry.content }),
  }));
}

function countFiles(entries: readonly ArchiveEntry[]): number {
  return entries.filter((entry) => entry.content !== undefined).length;
}

function hasCode(error: unknown, ...codes: string[]): boolean {
  return (
    error instanceof Error &&
    "code" in error &&
    codes.includes(String(error.code))
  );
}

async function canonicalPath(target: string): Promise<string> {
  try {
    return await realpath(target);
  } catch (error) {
    if (!hasCode(error, "ENOENT")) throw error;
    return path.join(
      await canonicalPath(path.dirname(target)),
      path.basename(target),
    );
  }
}

function contains(parent: string, child: string): boolean {
  const rel = path.relative(parent, child);
  return (
    rel !== ".." && !rel.startsWith(".." + path.sep) && !path.isAbsolute(rel)
  );
}

async function assertSafeOutputDirectory(
  outputDirectory: string,
  snapshotDirectory: string,
  inputs: readonly SuiteInput[],
  sdkTarballPath: string,
): Promise<{ readonly dest: string; readonly target: string }> {
  const dest = path.resolve(outputDirectory);
  const [target, canonicalSnapshot, canonicalSdk] = await Promise.all([
    canonicalPath(dest),
    realpath(snapshotDirectory),
    realpath(sdkTarballPath),
  ]);
  if (contains(target, canonicalSnapshot)) {
    throw new Error(
      `Output directory must not equal or contain the snapshot directory: ${dest}`,
    );
  }
  if (contains(target, canonicalSdk)) {
    throw new Error(
      `Output directory must not contain the source SDK tarball: ${dest}`,
    );
  }
  for (const input of inputs) {
    const canonicalRoot = await realpath(input.root);
    if (contains(target, canonicalRoot) || contains(canonicalRoot, target)) {
      throw new Error(
        `Output directory must not overlap ${input.suite} inputs: ${dest}`,
      );
    }
  }
  const reportsDir = path.join(canonicalSnapshot, "reports");
  if (contains(target, reportsDir) || contains(reportsDir, target)) {
    throw new Error(
      `Output directory must not overlap snapshot reports: ${dest}`,
    );
  }
  return { dest, target };
}

async function verifyIdenticalBundle(
  stagedFiles: readonly (readonly [string, Buffer | string])[],
  dest: string,
  target: string,
): Promise<void> {
  const existing = (await readdir(dest)).toSorted();
  const expected = stagedFiles.map(([name]) => name).toSorted();
  if (
    existing.length !== expected.length ||
    expected.some((name, index) => existing[index] !== name)
  ) {
    throw new Error(
      `Destination contains different files. Use a new or empty output directory: ${dest}`,
    );
  }
  for (const [name, data] of stagedFiles) {
    const current = path.join(dest, name);
    const bytes = typeof data === "string" ? Buffer.from(data, "utf8") : data;
    let identical = false;
    try {
      identical =
        (await realpath(current)) === path.join(target, name) &&
        (await lstat(current)).isFile() &&
        (await readFile(current)).equals(bytes);
    } catch (error) {
      if (!hasCode(error, "ENOENT")) throw error;
    }
    if (!identical) {
      throw new Error(
        `Destination contains different files. Use a new or empty output directory: ${dest}`,
      );
    }
  }
}

/** Atomically publish staged release files without ever deleting a non-empty destination. */
async function publishBundle(
  dest: string,
  target: string,
  stagedFiles: readonly (readonly [string, Buffer | string])[],
): Promise<void> {
  const parent = path.dirname(dest);
  await mkdir(parent, { recursive: true });
  const work = await mkdtemp(path.join(parent, ".pptxbench-bundle-"));
  try {
    await Promise.all(
      stagedFiles.map(([name, data]) => writeFile(path.join(work, name), data)),
    );
    try {
      await rmdir(dest);
    } catch (error) {
      if (!hasCode(error, "ENOENT", "ENOTEMPTY", "EEXIST")) throw error;
    }
    try {
      await rename(work, dest);
    } catch (error) {
      if (!hasCode(error, "ENOTEMPTY", "EEXIST", "EPERM", "EACCES"))
        throw error;
      if (!(await lstat(dest)).isDirectory()) throw error;
      await verifyIdenticalBundle(stagedFiles, dest, target);
    }
  } finally {
    await rm(work, { recursive: true, force: true });
  }
}

async function pack(): Promise<void> {
  let parsed;
  try {
    parsed = parseArgs({
      allowPositionals: true,
      options: {
        pptxdk: { type: "string" },
        tag: { type: "string" },
        "pptxdk-commit": { type: "string" },
        "out-dir": { type: "string" },
        help: { type: "boolean", default: false },
      },
    });
  } catch (error) {
    process.stderr.write(
      `${error instanceof Error ? error.message : String(error)}\n${usage}`,
    );
    process.exitCode = 2;
    return;
  }

  const { values, positionals } = parsed;
  if (values.help) {
    process.stdout.write(usage);
    return;
  }
  const tag = values.tag;
  const pptxdk = values.pptxdk;
  const commit = values["pptxdk-commit"];
  if (positionals.length !== 1 || !tag || !pptxdk) {
    process.stderr.write(usage);
    process.exitCode = 2;
    return;
  }
  if (!isValidSnapshotTag(tag)) {
    process.stderr.write(
      `Invalid snapshot tag "${tag}"; expected snapshot-YYYYMMDD or snapshot-YYYYMMDD-<N>.\n`,
    );
    process.exitCode = 2;
    return;
  }
  if (commit !== undefined && !isValidCommitSha(commit)) {
    process.stderr.write(
      `Invalid --pptxdk-commit "${commit}"; expected a 7-40 character hex SHA.\n`,
    );
    process.exitCode = 2;
    return;
  }

  const snapshot = path.resolve(positionals[0]!);
  const output = path.resolve(
    values["out-dir"] ?? path.join(snapshot, "release"),
  );
  const inputs = await resolveSuiteInputs(snapshot);
  const sdk = await readSdkTarball(pptxdk);
  await verifySdkMatchesInputs(sdk.version, inputs);
  const { dest, target } = await assertSafeOutputDirectory(
    output,
    snapshot,
    inputs,
    path.resolve(pptxdk),
  );

  const staging = await mkdtemp(path.join(tmpdir(), "pptxbench-pack-"));
  try {
    const reportsRoot = path.join(staging, "reports");
    await scoreSuites(inputs, reportsRoot);
    await verifyDeterministicReplay(inputs, snapshot, reportsRoot);

    const inputEntries: ArchiveEntry[] = [];
    for (const input of inputs) {
      inputEntries.push(
        ...(await collectEntries(input.root, input.suite + "/cases")),
      );
    }
    const reportEntries: ArchiveEntry[] = [];
    for (const input of inputs) {
      reportEntries.push(
        ...(await collectEntries(
          path.join(reportsRoot, input.suite),
          "reports/" + input.suite,
        )),
      );
    }

    const inputsBuffer = createArchive(inputEntries);
    const reportsBuffer = createArchive(reportEntries);
    const artifacts = [
      {
        fileName: inputsArchiveName,
        bytes: inputsBuffer.length,
        sha256: sha256Hex(inputsBuffer),
      },
      {
        fileName: reportsArchiveName,
        bytes: reportsBuffer.length,
        sha256: sha256Hex(reportsBuffer),
      },
      {
        fileName: sdkTarballName,
        bytes: sdk.bytes.length,
        sha256: sdk.sha256,
      },
    ] as const;

    const checksumsText = formatChecksums(artifacts);
    const releaseNotes = await renderReleaseNotes({
      tag,
      sdk: {
        name: sdk.name,
        version: sdk.version,
        sha256: sdk.sha256,
        ...(commit === undefined ? {} : { commit }),
      },
      artifacts,
      inputs,
      reportsRoot,
    });

    await publishBundle(dest, target, [
      [inputsArchiveName, inputsBuffer],
      [reportsArchiveName, reportsBuffer],
      [sdkTarballName, sdk.bytes],
      [checksumsFileName, checksumsText],
      [releaseNotesFileName, releaseNotes],
    ]);

    process.stdout.write(
      `Wrote ${path.join(dest, inputsArchiveName)} (${countFiles(inputEntries)} files)\n`,
    );
    process.stdout.write(
      `Wrote ${path.join(dest, reportsArchiveName)} (${countFiles(reportEntries)} files)\n`,
    );
    process.stdout.write(
      `Wrote ${path.join(dest, sdkTarballName)} (${sdk.name}@${sdk.version})\n`,
    );
    process.stdout.write(`Wrote ${path.join(dest, checksumsFileName)}\n`);
    process.stdout.write(`Wrote ${path.join(dest, releaseNotesFileName)}\n`);
  } finally {
    await rm(staging, { recursive: true, force: true });
  }
}

try {
  await pack();
} catch (error) {
  process.stderr.write(
    (error instanceof Error ? error.message : String(error)) + "\n",
  );
  process.exitCode = 1;
}
