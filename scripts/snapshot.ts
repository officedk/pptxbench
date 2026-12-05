import { spawn } from "node:child_process";
import { readdir, readFile, stat } from "node:fs/promises";
import path from "node:path";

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

export async function isDirectory(target: string): Promise<boolean> {
  try {
    return (await stat(target)).isDirectory();
  } catch (error) {
    if ((error as NodeJS.ErrnoException).code === "ENOENT") return false;
    throw error;
  }
}

async function isFile(target: string): Promise<boolean> {
  try {
    return (await stat(target)).isFile();
  } catch (error) {
    if ((error as NodeJS.ErrnoException).code === "ENOENT") return false;
    throw error;
  }
}

async function sampleDirectories(root: string): Promise<string[]> {
  const entries = await readdir(root, { withFileTypes: true });
  return entries
    .filter((entry) => entry.isDirectory())
    .map((entry) => entry.name)
    .sort();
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

/** Locate the three suite input packages below an external snapshot root. */
export async function resolveSuiteInputs(root: string): Promise<SuiteInput[]> {
  const resolved: SuiteInput[] = [];
  for (const suite of suites) {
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

/** Score one suite through its owning package and publish its output package. */
export async function scoreSuite(
  input: SuiteInput,
  outputDirectory: string,
): Promise<void> {
  const pnpm = process.env.npm_execpath ?? "pnpm";
  const [command, ...prefix] = /\.[cm]?js$/u.test(pnpm)
    ? [process.execPath, pnpm]
    : [pnpm];
  await new Promise<void>((complete, fail) => {
    const child = spawn(
      command,
      [
        ...prefix,
        "--offline",
        "--silent",
        "--fail-if-no-match",
        "--filter",
        "@pptxbench/" + input.suite,
        "run",
        "compare",
        ...(input.samples ? ["--suite"] : []),
        input.directory,
        outputDirectory,
      ],
      { stdio: ["ignore", "inherit", "inherit"] },
    );
    child.once("error", fail);
    child.once("close", (status) => {
      if (status === 0) complete();
      else fail(new Error(`Could not score ${input.suite}.`));
    });
  });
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
    for (const item of [...items].sort((left, right) =>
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
