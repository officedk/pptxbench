import { mkdtemp, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import path from "node:path";

import {
  compareTrees,
  isDirectory,
  readTree,
  resolveSuiteInputs,
  scoreSuite,
  verifyAgainstReference,
  type SuiteInput,
} from "./snapshot.ts";

const defaultOutput = path.join("dist", "reports");
const usage = `Usage: pnpm replay <inputs-dir> [output-dir] [--check]\n`;

async function replay(
  inputs: readonly SuiteInput[],
  output: string,
): Promise<void> {
  // Let every scorer finish writing before the caller inspects the outputs.
  const results = await Promise.allSettled(
    inputs.map((input) => scoreSuite(input, path.join(output, input.suite))),
  );
  for (const result of results) {
    if (result.status === "rejected") throw result.reason;
  }
}

async function verify(
  inputs: readonly SuiteInput[],
  inputsDirectory: string,
  output: string,
): Promise<void> {
  const staging = await mkdtemp(path.join(tmpdir(), "pptxbench-replay-"));
  try {
    await replay(inputs, staging);
    for (const input of inputs) {
      // A second recomputation must reproduce every published byte, with no extra or
      // missing artifacts in either direction.
      const differences = compareTrees(
        await readTree(path.join(staging, input.suite)),
        await readTree(path.join(output, input.suite)),
        true,
      );
      if (differences.length > 0)
        throw new Error(
          `Recomputation differs for ${input.suite}:\n` +
            differences.join("\n"),
        );
      // Reference outputs shipped next to the inputs must match as well.
      const reference = path.join(inputsDirectory, "reports", input.suite);
      if (!(await isDirectory(reference))) continue;
      await verifyAgainstReference(
        input.suite,
        reference,
        path.join(output, input.suite),
      );
    }
  } finally {
    await rm(staging, { recursive: true, force: true });
  }
}

const args = process.argv.slice(2);
const check = args.includes("--check");
const positional = args.filter((argument) => !argument.startsWith("-"));
const unknown = args.filter(
  (argument) => argument.startsWith("-") && argument !== "--check",
);

try {
  if (args.includes("--help")) {
    process.stdout.write(usage);
  } else if (
    unknown.length > 0 ||
    positional.length < 1 ||
    positional.length > 2
  ) {
    process.stderr.write(usage);
    process.exitCode = 2;
  } else {
    const inputsDirectory = path.resolve(positional[0]!);
    const output = path.resolve(positional[1] ?? defaultOutput);
    const inputs = await resolveSuiteInputs(inputsDirectory);
    await replay(inputs, output);
    if (check) await verify(inputs, inputsDirectory, output);
    process.stdout.write(`Reports written to ${output}\n`);
  }
} catch (error) {
  process.stderr.write(
    (error instanceof Error ? error.message : String(error)) + "\n",
  );
  process.exitCode = 1;
}
