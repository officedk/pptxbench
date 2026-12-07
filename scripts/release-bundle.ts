import { readFile } from "node:fs/promises";
import path from "node:path";

import { isFile, sha256Hex } from "./snapshot.ts";

export const inputsArchiveName = "pptxbench-inputs.tar.gz";
export const reportsArchiveName = "pptxbench-reports.tar.gz";
export const sdkTarballName = "pptxdk.tgz";
export const checksumsFileName = "SHA256SUMS";
export const releaseNotesFileName = "RELEASE.md";

/** Release assets covered by SHA256SUMS in fixed alphabetical order. */
export const hashedAssetNames = [
  inputsArchiveName,
  reportsArchiveName,
  sdkTarballName,
] as const;

/** Complete four-file attachment list uploaded to each snapshot GitHub Release. */
export const releaseAssetNames = [
  inputsArchiveName,
  reportsArchiveName,
  sdkTarballName,
  checksumsFileName,
] as const;

const snapshotTagPattern = /^snapshot-(\d{4})(\d{2})(\d{2})(?:-([1-9]\d*))?$/u;
const commitShaPattern = /^[0-9a-f]{7,40}$/iu;

export function isValidSnapshotTag(tag: string): boolean {
  const match = snapshotTagPattern.exec(tag);
  if (!match) return false;
  const year = Number(match[1]);
  const month = Number(match[2]);
  const day = Number(match[3]);
  const parsed = new Date(Date.UTC(year, month - 1, day));
  return (
    parsed.getUTCFullYear() === year &&
    parsed.getUTCMonth() === month - 1 &&
    parsed.getUTCDate() === day
  );
}

export function isValidCommitSha(commit: string): boolean {
  return commitShaPattern.test(commit);
}

/** Format standard sha256sum -c compatible checksum lines. */
export function formatChecksums(
  entries: readonly { readonly fileName: string; readonly sha256: string }[],
): string {
  return (
    entries.map(({ sha256, fileName }) => `${sha256}  ${fileName}`).join("\n") +
    "\n"
  );
}

/** Verify a staged release bundle directory before publishing it to GitHub Releases. */
export async function verifyReleaseBundle(
  bundleDirectory: string,
  expectedTag: string,
): Promise<{
  readonly notesPath: string;
  readonly assetPaths: readonly string[];
}> {
  const notesPath = path.join(bundleDirectory, releaseNotesFileName);
  if (!(await isFile(notesPath))) {
    throw new Error(`Missing ${releaseNotesFileName} in ${bundleDirectory}`);
  }
  const notes = await readFile(notesPath, "utf8");
  const firstLine = notes.split("\n", 1)[0]?.trim();
  if (firstLine !== `# ${expectedTag}`) {
    throw new Error(
      `${releaseNotesFileName} targets ${JSON.stringify(firstLine)}, expected "# ${expectedTag}"`,
    );
  }

  for (const name of releaseAssetNames) {
    const filePath = path.join(bundleDirectory, name);
    if (!(await isFile(filePath))) {
      throw new Error(`Missing release asset ${name} in ${bundleDirectory}`);
    }
  }

  const checksumsPath = path.join(bundleDirectory, checksumsFileName);
  const rawChecksums = (await readFile(checksumsPath, "utf8")).trim();
  const lines = rawChecksums === "" ? [] : rawChecksums.split("\n");
  const recorded = new Map<string, string>();
  for (const line of lines) {
    const match = /^([0-9a-f]{64}) {2}(.+)$/u.exec(line);
    if (!match) {
      throw new Error(`Malformed line in ${checksumsFileName}: ${line}`);
    }
    const [, digest, fileName] = match;
    if (recorded.has(fileName!)) {
      throw new Error(`Duplicate entry in ${checksumsFileName}: ${fileName}`);
    }
    recorded.set(fileName!, digest!);
  }

  const expectedOrder = [...hashedAssetNames];
  const actualOrder = [...recorded.keys()];
  if (
    actualOrder.length !== expectedOrder.length ||
    expectedOrder.some((name, index) => actualOrder[index] !== name)
  ) {
    throw new Error(
      `${checksumsFileName} must list exactly ${expectedOrder.join(", ")}; found ${actualOrder.join(", ")}`,
    );
  }

  for (const name of hashedAssetNames) {
    const actual = sha256Hex(await readFile(path.join(bundleDirectory, name)));
    const expected = recorded.get(name);
    if (actual !== expected) {
      throw new Error(
        `SHA-256 mismatch for ${name}: expected ${expected}, got ${actual}`,
      );
    }
  }

  return {
    notesPath,
    assetPaths: releaseAssetNames.map((name) =>
      path.join(bundleDirectory, name),
    ),
  };
}
