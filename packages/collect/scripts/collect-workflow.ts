import { execFile, spawn } from "node:child_process";
import { createHash, randomUUID } from "node:crypto";
import {
  cp,
  lstat,
  mkdir,
  mkdtemp,
  readFile,
  readdir,
  rm,
  stat,
} from "node:fs/promises";
import { tmpdir } from "node:os";
import { dirname, join, resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { parseArgs, promisify } from "node:util";

import { compare } from "@pptxbench/workflow-perf";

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

async function putArtifact(
  input: string,
  destination: string,
  staging: string,
): Promise<string> {
  const source = resolve(input);
  const info = await stat(source);
  if (info.isDirectory()) {
    const packing = await mkdtemp(join(staging, "npm-pack-"));
    const { stdout } = await exec(
      "npm",
      [
        "pack",
        source,
        "--pack-destination",
        packing,
        "--ignore-scripts",
        "--json",
      ],
      { cwd: staging },
    );
    const [{ filename }] = JSON.parse(stdout) as [{ filename: string }];
    await cp(join(packing, filename), destination);
  } else {
    if (!info.isFile() || !source.endsWith(".tgz"))
      throw new Error(
        `Expected a .tgz artifact or package directory: ${source}`,
      );
    await cp(source, destination);
  }
  return createHash("sha256")
    .update(await readFile(destination))
    .digest("hex");
}

async function run(): Promise<void> {
  const { values } = parseArgs({
    options: {
      pptxdk: { type: "string" },
      validator: { type: "string" },
      output: { type: "string" },
      "base-image": { type: "string" },
      "pptxdk-revision": { type: "string" },
      "runtime-lock": { type: "string" },
      help: { type: "boolean" },
    },
  });
  const { pptxdk, validator, output } = values;
  if (values.help || !pptxdk || !validator || !output) {
    console.log(
      [
        "Usage: workflow-perf --pptxdk <tgz-or-dir> --validator <tgz-or-dir> --output <new-dir>",
        "       [--base-image <local-image>] [--pptxdk-revision <commit>] [--runtime-lock <file>]",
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
    const sdkSha = await putArtifact(
      pptxdk,
      join(artifactDirectory, "pptxdk.tgz"),
      staging,
    );
    const validatorSha = await putArtifact(
      validator,
      join(artifactDirectory, "validation.tgz"),
      staging,
    );
    const suppliedLock = values["runtime-lock"];
    if (suppliedLock)
      await cp(
        resolve(suppliedLock),
        join(artifactDirectory, "runtime-lock.json"),
      );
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
    const baseDigest = await docker([
      "image",
      "inspect",
      "--format",
      '{{index .Config.Labels "org.opencontainers.image.base.digest"}}',
      base,
    ]);
    if (!/^sha256:[a-f0-9]{64}$/u.test(baseDigest))
      throw new Error(
        `Collector image is missing its OCI base digest: ${base}`,
      );
    await dockerStream([
      "build",
      "--tag",
      measured,
      "--build-arg",
      `BASE_IMAGE=${base}`,
      context,
    ]);
    const measuredId = await docker([
      "image",
      "inspect",
      "--format",
      "{{.Id}}",
      measured,
    ]);
    container = await docker([
      "create",
      "--init",
      "--network=none",
      "--name",
      tag,
      "--env",
      `PPTXBENCH_BASE_IMAGE_DIGEST=${baseDigest}`,
      "--env",
      `PPTXBENCH_COLLECTOR_IMAGE_ID=${measuredId}`,
      "--env",
      `PPTXBENCH_PPTXDK_SHA256=${sdkSha}`,
      "--env",
      `PPTXBENCH_VALIDATION_SHA256=${validatorSha}`,
      "--env",
      `PPTXBENCH_PPTXDK_REVISION=${values["pptxdk-revision"] ?? ""}`,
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
