import { execFile, spawn } from "node:child_process";
import { createHash, randomUUID } from "node:crypto";
import {
  copyFile,
  cp,
  lstat,
  mkdir,
  mkdtemp,
  readFile,
  readdir,
  rm,
} from "node:fs/promises";
import { tmpdir } from "node:os";
import { dirname, join, resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { parseArgs, promisify } from "node:util";

import { compare } from "@pptxbench/workflow-perf";

import { resolveArtifact } from "./local-artifact.ts";

const exec = promisify(execFile);
const packageDirectory = fileURLToPath(new URL("../", import.meta.url));

function docker(args: string[]): Promise<string> {
  return exec("docker", args).then(({ stdout }) => stdout.trim());
}

async function dockerStream(args: string[]): Promise<void> {
  await new Promise<void>((finish, reject) => {
    const child = spawn("docker", args, { stdio: "inherit" });
    child.once("error", reject);
    child.once("exit", (code, signal) => {
      if (code === 0) finish();
      else reject(new Error(`docker ${args[0]} failed: ${code ?? signal}`));
    });
  });
}

async function run(): Promise<void> {
  const { values } = parseArgs({
    options: {
      pptxdk: { type: "string" },
      output: { type: "string" },
      "base-image": { type: "string" },
      help: { type: "boolean" },
    },
  });
  const { pptxdk, output } = values;
  if (values.help || !pptxdk || !output) {
    console.log(
      [
        "Usage: workflow-perf --pptxdk <tarball.tgz> --output <new-dir>",
        "       [--base-image <local-image>]",
      ].join("\n"),
    );
    if (!values.help) process.exitCode = 1;
    return;
  }

  const destination = resolve(output);
  if (
    await lstat(destination).catch((error: NodeJS.ErrnoException) => {
      if (error.code !== "ENOENT") throw error;
    })
  )
    throw new Error(`Output already exists: ${destination}`);
  const artifact = await resolveArtifact(pptxdk);
  const staging = await mkdtemp(join(tmpdir(), "pptxbench-collect-"));
  const tag = `pptxbench-workflow-${randomUUID()}`;
  const base = values["base-image"] ?? `${tag}:base`;
  const measured = `${tag}:measured`;
  let container: string | undefined;
  try {
    const context = join(staging, "context");
    const artifactDirectory = join(context, "artifacts");
    const sourceDirectory = join(context, "collect");
    await mkdir(artifactDirectory, { recursive: true });
    await mkdir(join(sourceDirectory, "vendor"), { recursive: true });
    const stagedArtifact = join(artifactDirectory, "pptxdk.tgz");
    await copyFile(artifact, stagedArtifact);
    const sdkSha = createHash("sha256")
      .update(await readFile(stagedArtifact))
      .digest("hex");
    for (const file of [
      "package.json",
      "src",
      "scripts",
      "assets",
      "vendor/pptx.source.json",
    ]) {
      await cp(join(packageDirectory, file), join(sourceDirectory, file), {
        recursive: true,
      });
    }
    const dockerfile = join(context, "Dockerfile");
    await cp(join(packageDirectory, "docker/workflow.Dockerfile"), dockerfile);

    if (!values["base-image"])
      await dockerStream([
        "build",
        "--tag",
        base,
        "-f",
        join(packageDirectory, "Dockerfile"),
        packageDirectory,
      ]);
    await dockerStream([
      "build",
      "--tag",
      measured,
      "--build-arg",
      `BASE_IMAGE=${base}`,
      context,
    ]);
    container = await docker([
      "create",
      "--init",
      "--network=none",
      "--name",
      tag,
      "--env",
      `PPTXBENCH_PPTXDK_SHA256=${sdkSha}`,
      measured,
      "node",
      "collect/scripts/run-workflow.ts",
      "/tmp/workflow-input",
    ]);
    await dockerStream(["start", "--attach", container]);
    const input = join(staging, "input");
    await docker(["cp", `${container}:/tmp/workflow-input`, input]);
    await compare(input, join(staging, "verification"));

    await mkdir(dirname(destination), { recursive: true });
    await mkdir(destination);
    try {
      for (const entry of await readdir(input)) {
        await cp(join(input, entry), join(destination, entry), {
          errorOnExist: true,
          force: false,
        });
      }
    } catch (error) {
      await rm(destination, { recursive: true, force: true });
      throw error;
    }
    console.log(`Collected workflow input: ${destination}`);
  } finally {
    if (container) await docker(["rm", "--force", container]).catch(() => {});
    await docker(["image", "rm", measured]).catch(() => {});
    if (!values["base-image"])
      await docker(["image", "rm", base]).catch(() => {});
    await rm(staging, { recursive: true, force: true });
  }
}

try {
  await run();
} catch (error) {
  console.error(error instanceof Error ? error.message : String(error));
  process.exitCode = 1;
}
