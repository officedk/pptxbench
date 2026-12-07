import path from "node:path";
import { parseArgs } from "node:util";

import {
  isSuite,
  readSdkTarball,
  resolveSuiteInputs,
  scoreSuites,
  suites,
  verifyDeterministicReplay,
  verifySdkMatchesInputs,
  type Suite,
} from "./snapshot.ts";

const defaultOutput = path.join("dist", "reports");
const usage =
  "Usage: pnpm replay <inputs-dir> [output-dir] [--suite <render-consistency|roundtrip-fidelity|workflow-perf>] [--pptxdk <tarball.tgz>] [--check]\n";

async function run(): Promise<void> {
  let parsed;
  try {
    parsed = parseArgs({
      allowPositionals: true,
      options: {
        suite: { type: "string" },
        pptxdk: { type: "string" },
        check: { type: "boolean", default: false },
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
  if (positionals.length < 1 || positionals.length > 2) {
    process.stderr.write(usage);
    process.exitCode = 2;
    return;
  }

  let selected: readonly Suite[] = suites;
  if (values.suite !== undefined) {
    if (!isSuite(values.suite)) {
      process.stderr.write(`Unknown suite: ${values.suite}\n${usage}`);
      process.exitCode = 2;
      return;
    }
    selected = [values.suite];
  }

  const inputsDirectory = path.resolve(positionals[0]!);
  const output = path.resolve(positionals[1] ?? defaultOutput);
  const inputs = await resolveSuiteInputs(inputsDirectory, selected);
  if (values.pptxdk !== undefined) {
    const sdk = await readSdkTarball(values.pptxdk);
    await verifySdkMatchesInputs(sdk.version, inputs);
  }
  await scoreSuites(inputs, output);
  if (values.check) {
    await verifyDeterministicReplay(inputs, inputsDirectory, output);
  }
  process.stdout.write(`Reports written to ${output}\n`);
}

try {
  await run();
} catch (error) {
  process.stderr.write(
    (error instanceof Error ? error.message : String(error)) + "\n",
  );
  process.exitCode = 1;
}
