import { mkdir, mkdtemp, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import path from "node:path";

import {
  isDirectory,
  readEntries,
  resolveSuiteInputs,
  scoreSuite,
  verifyAgainstReference,
} from "./snapshot.ts";
import { createArchive, type ArchiveEntry } from "./tar.ts";

const usage = "Usage: pnpm snapshot:pack <snapshot-dir> [output-dir]\n";
const inputsArchive = "pptxbench-inputs.tar.gz";
const reportsArchive = "pptxbench-reports.tar.gz";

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
  const args = process.argv.slice(2);
  const positional = args.filter((argument) => !argument.startsWith("-"));
  if (args.includes("--help")) {
    process.stdout.write(usage);
    return;
  }
  if (
    args.some((argument) => argument.startsWith("-")) ||
    positional.length < 1 ||
    positional.length > 2
  ) {
    process.stderr.write(usage);
    process.exitCode = 2;
    return;
  }
  const snapshot = path.resolve(positional[0]!);
  const output = path.resolve(positional[1] ?? snapshot);
  const inputs = await resolveSuiteInputs(snapshot);

  const staging = await mkdtemp(path.join(tmpdir(), "pptxbench-pack-"));
  try {
    // Scoring the snapshot validates its input packages and produces the
    // offline output packages that the reports archive carries.
    for (const input of inputs)
      await scoreSuite(input, path.join(staging, input.suite));

    const reports: { suite: string; directory: string }[] = [];
    for (const input of inputs) {
      const reference = path.join(snapshot, "reports", input.suite);
      const computed = path.join(staging, input.suite);
      if (await isDirectory(reference)) {
        await verifyAgainstReference(input.suite, reference, computed);
        reports.push({ suite: input.suite, directory: reference });
      } else {
        reports.push({ suite: input.suite, directory: computed });
      }
    }

    const inputEntries: ArchiveEntry[] = [];
    for (const input of inputs)
      inputEntries.push(
        ...(await collectEntries(input.root, input.suite + "/cases")),
      );
    const reportEntries: ArchiveEntry[] = [];
    for (const report of reports)
      reportEntries.push(
        ...(await collectEntries(report.directory, "reports/" + report.suite)),
      );

    await mkdir(output, { recursive: true });
    const inputsPath = path.join(output, inputsArchive);
    const reportsPath = path.join(output, reportsArchive);
    await writeFile(inputsPath, createArchive(inputEntries));
    await writeFile(reportsPath, createArchive(reportEntries));
    process.stdout.write(
      `Wrote ${inputsPath} (${countFiles(inputEntries)} files)\n`,
    );
    process.stdout.write(
      `Wrote ${reportsPath} (${countFiles(reportEntries)} files)\n`,
    );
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
