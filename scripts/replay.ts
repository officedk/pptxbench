import { spawnSync } from "node:child_process";
import { mkdtemp, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join, resolve } from "node:path";

// pnpm runs each compare command in the package that owns its published input.
const publishedInputs = {
  "render-consistency": ["--suite", "cases"],
  "roundtrip-fidelity": ["--suite", "cases"],
  "workflow-perf": ["cases/agent-workflow"],
} as const;

function replay(output: string): void {
  const pnpm = process.env.npm_execpath ?? "pnpm";
  const [command, ...prefix] = /\.[cm]?js$/u.test(pnpm)
    ? [process.execPath, pnpm]
    : [pnpm];
  for (const [benchmark, inputArgs] of Object.entries(publishedInputs)) {
    const result = spawnSync(
      command,
      [
        ...prefix,
        "--offline",
        "--silent",
        "--fail-if-no-match",
        "--filter",
        "@pptxbench/" + benchmark,
        "run",
        "compare",
        ...inputArgs,
        resolve(output, benchmark),
      ],
      { stdio: ["ignore", "inherit", "inherit"] },
    );
    if (result.error) throw result.error;
    if (result.status !== 0) throw new Error(`Could not replay ${benchmark}.`);
  }
}

const defaultOutput = join("dist", "reports");
const usage = `Usage: pnpm replay [output-dir] (default: ${defaultOutput})\n`;
const [output, ...extra] = process.argv.slice(2);

try {
  if (
    extra.length > 0 ||
    output === "" ||
    (output?.startsWith("-") && output !== "--check" && output !== "--help")
  ) {
    process.stderr.write(usage);
    process.exitCode = 2;
  } else if (output === "--help") {
    process.stdout.write(usage);
  } else if (output === "--check") {
    const staging = await mkdtemp(join(tmpdir(), "pptxbench-replay-"));
    try {
      replay(staging);
      // The scorers compare every generated file against the first output.
      replay(staging);
    } finally {
      await rm(staging, { recursive: true, force: true });
    }
  } else {
    const directory = resolve(output ?? defaultOutput);
    replay(directory);
    process.stdout.write(`Reports written to ${directory}\n`);
  }
} catch (error) {
  process.stderr.write(
    (error instanceof Error ? error.message : String(error)) + "\n",
  );
  process.exitCode = 1;
}
