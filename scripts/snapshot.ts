import { createHash } from "node:crypto";
import { mkdtemp, readdir, readFile, rm, stat } from "node:fs/promises";
import { tmpdir } from "node:os";
import path from "node:path";
import { Worker } from "node:worker_threads";

import { compareSuite as scoreRenderConsistency } from "@pptxbench/render-consistency";
import { compareSuite as scoreRoundtripFidelity } from "@pptxbench/roundtrip-fidelity";
import { compare as scoreWorkflowPerf } from "@pptxbench/workflow-perf";

import { extractTarEntry } from "./tar.ts";

/** The scored suites and the snapshot directory contract they share. */
export const suites = [
  "render-consistency",
  "roundtrip-fidelity",
  "workflow-perf",
] as const;

export type Suite = (typeof suites)[number];

export type SuiteInput = {
  readonly suite: Suite;
  /** The suite's input root inside the snapshot. */
  readonly root: string;
  /** The directory handed to the suite scorer. */
  readonly directory: string;
  /** Whether the scorer reads a directory of samples or a single package. */
  readonly samples: boolean;
};

export type SdkTarball = {
  readonly name: "@officedk/pptxdk";
  readonly version: string;
  readonly bytes: Buffer;
  readonly sha256: string;
};

const workerUrl = new URL("./score-worker.ts", import.meta.url);

export function isSuite(value: string): value is Suite {
  return (suites as readonly string[]).includes(value);
}

export function sha256Hex(bytes: Buffer): string {
  return createHash("sha256").update(bytes).digest("hex");
}

function isEnoent(error: unknown): boolean {
  return (
    typeof error === "object" &&
    error !== null &&
    "code" in error &&
    error.code === "ENOENT"
  );
}

export async function isDirectory(target: string): Promise<boolean> {
  try {
    return (await stat(target)).isDirectory();
  } catch (error) {
    if (isEnoent(error)) return false;
    throw error;
  }
}

export async function isFile(target: string): Promise<boolean> {
  try {
    return (await stat(target)).isFile();
  } catch (error) {
    if (isEnoent(error)) return false;
    throw error;
  }
}

export async function sampleDirectories(root: string): Promise<string[]> {
  const entries = await readdir(root, { withFileTypes: true });
  return entries
    .filter((entry) => entry.isDirectory())
    .map((entry) => entry.name)
    .toSorted();
}

/** The workflow suite scores exactly one input package per snapshot. */
async function workflowPackage(root: string): Promise<string> {
  if (await isFile(path.join(root, "case.json"))) return root;
  const packages: string[] = [];
  for (const sample of await sampleDirectories(root)) {
    if (await isFile(path.join(root, sample, "case.json")))
      packages.push(path.join(root, sample));
  }
  if (packages.length !== 1)
    throw new Error(
      `Expected exactly one workflow input package in ${root}, found ${packages.length}`,
    );
  return packages[0]!;
}

/** Locate the requested suite input packages below an external snapshot root. */
export async function resolveSuiteInputs(
  root: string,
  selected: readonly Suite[] = suites,
): Promise<SuiteInput[]> {
  const resolved: SuiteInput[] = [];
  for (const suite of selected) {
    const candidates = [
      path.join(root, suite, "cases"),
      path.join(root, suite),
    ];
    let directory: string | undefined;
    for (const candidate of candidates) {
      if (await isDirectory(candidate)) {
        directory = candidate;
        break;
      }
    }
    if (directory === undefined)
      throw new Error(`Expected a ${suite} input directory in ${root}`);
    if (suite === "workflow-perf") {
      resolved.push({
        suite,
        root: directory,
        directory: await workflowPackage(directory),
        samples: false,
      });
      continue;
    }
    if (await isFile(path.join(directory, "case.json")))
      throw new Error(`Expected a directory of samples in ${directory}`);
    if ((await sampleDirectories(directory)).length === 0)
      throw new Error(`Expected at least one sample directory in ${directory}`);
    resolved.push({ suite, root: directory, directory, samples: true });
  }
  return resolved;
}

/** Score one suite directly through its owning package's public library export. */
export async function scoreSuite(
  input: SuiteInput,
  outputDirectory: string,
): Promise<void> {
  if (input.suite === "render-consistency") {
    await scoreRenderConsistency(input.directory, outputDirectory);
  } else if (input.suite === "roundtrip-fidelity") {
    await scoreRoundtripFidelity(input.directory, outputDirectory);
  } else {
    await scoreWorkflowPerf(input.directory, outputDirectory);
  }
}

function scoreSuiteInWorker(
  input: SuiteInput,
  outputDirectory: string,
): Promise<void> {
  return new Promise<void>((complete, fail) => {
    const worker = new Worker(workerUrl, {
      workerData: {
        suite: input.suite,
        directory: input.directory,
        outputDirectory,
      },
      execArgv: ["--conditions=source"],
    });
    let settled = false;
    worker.once("error", (error) => {
      if (settled) return;
      settled = true;
      fail(error);
    });
    worker.once("exit", (code) => {
      if (settled) return;
      settled = true;
      if (code === 0) complete();
      else fail(new Error(`Could not score ${input.suite} (exit ${code}).`));
    });
  });
}

/** Score selected suites concurrently via worker threads when running more than one suite. */
export async function scoreSuites(
  inputs: readonly SuiteInput[],
  outputRoot: string,
): Promise<void> {
  if (inputs.length === 1) {
    const only = inputs[0]!;
    await scoreSuite(only, path.join(outputRoot, only.suite));
    return;
  }
  const results = await Promise.allSettled(
    inputs.map((input) =>
      scoreSuiteInWorker(input, path.join(outputRoot, input.suite)),
    ),
  );
  for (const result of results) {
    if (result.status === "rejected") throw result.reason;
  }
}

/** Parse and validate an @officedk/pptxdk release tarball without external tools. */
export async function readSdkTarball(tarballPath: string): Promise<SdkTarball> {
  const resolved = path.resolve(tarballPath);
  if (!(await isFile(resolved)))
    throw new Error(`Expected an existing SDK tarball file: ${resolved}`);
  const bytes = await readFile(resolved);
  const manifestBytes = extractTarEntry(bytes, "package/package.json");
  if (manifestBytes === undefined)
    throw new Error(`SDK tarball is missing package/package.json: ${resolved}`);
  let parsed: unknown;
  try {
    parsed = JSON.parse(manifestBytes.toString("utf8")) as unknown;
  } catch (error) {
    throw new Error(
      `Invalid package/package.json in ${resolved}: ${error instanceof Error ? error.message : String(error)}`,
      { cause: error },
    );
  }
  if (typeof parsed !== "object" || parsed === null || Array.isArray(parsed)) {
    throw new Error(`Invalid package/package.json object in ${resolved}`);
  }
  const { name, version } = parsed as { name?: unknown; version?: unknown };
  if (name !== "@officedk/pptxdk") {
    throw new Error(
      `Expected package name "@officedk/pptxdk" in ${resolved}, got ${JSON.stringify(name)}`,
    );
  }
  if (typeof version !== "string" || version.trim().length === 0) {
    throw new Error(
      `Expected a non-empty package version in ${resolved}, got ${JSON.stringify(version)}`,
    );
  }
  return {
    name,
    version,
    bytes,
    sha256: sha256Hex(bytes),
  };
}

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === "object" && value !== null && !Array.isArray(value);
}

/** Verify that every pptxdk version recorded in the input packages matches the supplied SDK tarball. */
export async function verifySdkMatchesInputs(
  sdkVersion: string,
  inputs: readonly SuiteInput[],
): Promise<void> {
  const mismatches: string[] = [];

  for (const input of inputs) {
    if (input.samples) {
      for (const sample of await sampleDirectories(input.directory)) {
        const manifestPath = path.join(input.directory, sample, "case.json");
        const parsed = JSON.parse(
          await readFile(manifestPath, "utf8"),
        ) as unknown;
        const groups =
          isRecord(parsed) && isRecord(parsed.groups)
            ? parsed.groups
            : undefined;
        const pptxdkKeys = groups
          ? Object.keys(groups).filter(
              (key) => key === "pptxdk" || key.startsWith("pptxdk-"),
            )
          : [];
        if (pptxdkKeys.length === 0) {
          mismatches.push(
            `${input.suite}/${sample}: missing pptxdk group entry in case.json`,
          );
          continue;
        }
        for (const key of pptxdkKeys) {
          const entry = groups![key];
          const recorded = isRecord(entry) ? entry.version : undefined;
          if (recorded !== sdkVersion) {
            mismatches.push(
              `${input.suite}/${sample} groups.${key}.version is ${JSON.stringify(recorded)}, expected ${JSON.stringify(sdkVersion)}`,
            );
          }
        }
      }
      continue;
    }

    const manifestPath = path.join(input.directory, "case.json");
    const parsed = JSON.parse(await readFile(manifestPath, "utf8")) as unknown;
    const environment =
      isRecord(parsed) && isRecord(parsed.environment)
        ? parsed.environment
        : undefined;
    const toolVersions =
      environment && isRecord(environment.toolVersions)
        ? environment.toolVersions
        : undefined;
    const toolVersion = toolVersions?.pptxdk;
    if (toolVersion !== sdkVersion) {
      mismatches.push(
        `${input.suite} environment.toolVersions.pptxdk is ${JSON.stringify(toolVersion)}, expected ${JSON.stringify(sdkVersion)}`,
      );
    }
    const groups =
      isRecord(parsed) && isRecord(parsed.groups) ? parsed.groups : undefined;
    const pptxdkKeys = groups
      ? Object.keys(groups).filter(
          (key) => key === "pptxdk" || key.startsWith("pptxdk-"),
        )
      : [];
    if (pptxdkKeys.length === 0) {
      mismatches.push(
        `${input.suite}: missing pptxdk group entry in case.json`,
      );
      continue;
    }
    for (const key of pptxdkKeys) {
      const entry = groups![key];
      const recorded = isRecord(entry) ? entry.version : undefined;
      if (recorded !== sdkVersion) {
        mismatches.push(
          `${input.suite} groups.${key}.version is ${JSON.stringify(recorded)}, expected ${JSON.stringify(sdkVersion)}`,
        );
      }
    }
  }

  if (mismatches.length > 0) {
    throw new Error(
      `SDK tarball version ${sdkVersion} does not match snapshot inputs:\n` +
        mismatches.join("\n"),
    );
  }
}

export type TreeEntry = {
  /** The path relative to the read root, using forward slashes. */
  readonly path: string;
  /** The file content. A directory carries no content. */
  readonly content?: Buffer | undefined;
};

/** Read every regular file and directory below a root in a stable order. */
export async function readEntries(root: string): Promise<TreeEntry[]> {
  const entries: TreeEntry[] = [];
  async function visit(directory: string, prefix: string): Promise<void> {
    const items = await readdir(directory, { withFileTypes: true });
    for (const item of items.toSorted((left, right) =>
      left.name < right.name ? -1 : left.name > right.name ? 1 : 0,
    )) {
      const name = prefix ? prefix + "/" + item.name : item.name;
      if (item.isDirectory()) {
        entries.push({ path: name });
        await visit(path.join(directory, item.name), name);
      } else if (item.isFile()) {
        entries.push({
          path: name,
          content: await readFile(path.join(directory, item.name)),
        });
      } else {
        throw new Error("Expected a regular file or directory: " + name);
      }
    }
  }
  await visit(root, "");
  return entries;
}

/** Read every regular file below a root, keyed by its relative path. */
export async function readTree(root: string): Promise<Map<string, Buffer>> {
  const files = new Map<string, Buffer>();
  for (const entry of await readEntries(root)) {
    if (entry.content !== undefined) files.set(entry.path, entry.content);
  }
  return files;
}

/** Report every expected file that is missing from or differs in the actual
 * tree. An exact comparison also reports files that the actual tree adds. */
export function compareTrees(
  expected: ReadonlyMap<string, Buffer>,
  actual: ReadonlyMap<string, Buffer>,
  exact = false,
): string[] {
  const differences: string[] = [];
  for (const [name, bytes] of expected) {
    const other = actual.get(name);
    if (other === undefined) differences.push("missing file: " + name);
    else if (!other.equals(bytes))
      differences.push("different content: " + name);
  }
  if (exact) {
    for (const name of actual.keys()) {
      if (!expected.has(name)) differences.push("unexpected file: " + name);
    }
  }
  return differences;
}

/** Fail unless a recomputation reproduces the reference outputs byte for byte. */
export async function verifyAgainstReference(
  suite: string,
  reference: string,
  computed: string,
): Promise<void> {
  const differences = compareTrees(
    await readTree(reference),
    await readTree(computed),
    true,
  );
  if (differences.length > 0)
    throw new Error(
      `Recomputation differs from the reference outputs for ${suite}:\n` +
        differences.join("\n"),
    );
}

/** Score once more in an isolated staging directory and assert byte-identity
 * against both the primary output and any shipped reference reports. */
export async function verifyDeterministicReplay(
  inputs: readonly SuiteInput[],
  inputsDirectory: string,
  primaryOutput: string,
): Promise<void> {
  const staging = await mkdtemp(path.join(tmpdir(), "pptxbench-verify-"));
  try {
    await scoreSuites(inputs, staging);
    for (const input of inputs) {
      const differences = compareTrees(
        await readTree(path.join(staging, input.suite)),
        await readTree(path.join(primaryOutput, input.suite)),
        true,
      );
      if (differences.length > 0)
        throw new Error(
          `Recomputation differs for ${input.suite}:\n` +
            differences.join("\n"),
        );
      const reference = path.join(inputsDirectory, "reports", input.suite);
      if (!(await isDirectory(reference))) continue;
      await verifyAgainstReference(
        input.suite,
        reference,
        path.join(primaryOutput, input.suite),
      );
    }
  } finally {
    await rm(staging, { recursive: true, force: true });
  }
}
