import { spawn } from "node:child_process";
import { mkdtemp, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join, resolve } from "node:path";

// pnpm runs each compare command in the package that owns its published input.
const publishedInputs = {
  "render-consistency": ["--suite", "cases"],
  "roundtrip-fidelity": ["--suite", "cases"],
  "workflow-perf": ["cases/agent-workflow"],
} as const;

async function replay(output: string): Promise<void> {
  const pnpm = process.env.npm_execpath ?? "pnpm";
  const [command, ...prefix] = /\.[cm]?js$/u.test(pnpm)
    ? [process.execPath, pnpm]
    : [pnpm];
  // Let every scorer finish writing before the caller removes its staging directory.
  const results = await Promise.allSettled(
    Object.entries(publishedInputs).map(
      ([benchmark, inputArgs]) =>
        new Promise<void>((complete, fail) => {
          const child = spawn(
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
          child.once("error", fail);
          child.once("close", (status) => {
            if (status === 0) complete();
            else fail(new Error(`Could not replay ${benchmark}.`));
          });
        }),
    ),
  );
  for (const result of results) {
    if (result.status === "rejected") throw result.reason;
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
      await replay(staging);
      // The scorers compare every generated file against the first output.
      await replay(staging);
    } finally {
      await rm(staging, { recursive: true, force: true });
    }
  } else {
    const directory = resolve(output ?? defaultOutput);
    await replay(directory);
    process.stdout.write(`Reports written to ${directory}\n`);
  }
} catch (error) {
  process.stderr.write(
    (error instanceof Error ? error.message : String(error)) + "\n",
  );
  process.exitCode = 1;
}
