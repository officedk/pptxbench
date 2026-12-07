import { mkdir, mkdtemp, rename, rm, writeFile } from "node:fs/promises";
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

    // Stage all release files on the destination filesystem before swapping them into place.
    const parent = path.dirname(output);
    await mkdir(parent, { recursive: true });
    const bundleStage = await mkdtemp(path.join(parent, ".pptxbench-bundle-"));
    try {
      const stagedFiles = [
        [inputsArchiveName, inputsBuffer],
        [reportsArchiveName, reportsBuffer],
        [sdkTarballName, sdk.bytes],
        [checksumsFileName, checksumsText],
        [releaseNotesFileName, releaseNotes],
      ] as const;
      await Promise.all(
        stagedFiles.map(([name, data]) =>
          writeFile(path.join(bundleStage, name), data),
        ),
      );
      await rm(output, { recursive: true, force: true });
      await rename(bundleStage, output);
    } catch (error) {
      await rm(bundleStage, { recursive: true, force: true });
      throw error;
    }

    process.stdout.write(
      `Wrote ${path.join(output, inputsArchiveName)} (${countFiles(inputEntries)} files)\n`,
    );
    process.stdout.write(
      `Wrote ${path.join(output, reportsArchiveName)} (${countFiles(reportEntries)} files)\n`,
    );
    process.stdout.write(
      `Wrote ${path.join(output, sdkTarballName)} (${sdk.name}@${sdk.version})\n`,
    );
    process.stdout.write(`Wrote ${path.join(output, checksumsFileName)}\n`);
    process.stdout.write(`Wrote ${path.join(output, releaseNotesFileName)}\n`);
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
