import { execFileSync, spawn } from "node:child_process";
import path from "node:path";
import { parseArgs } from "node:util";

import { isValidSnapshotTag, verifyReleaseBundle } from "./release-bundle.ts";

const usage =
  "Usage: pnpm snapshot:release <bundle-dir> --tag <snapshot-YYYYMMDD[-N]> [--prerelease] [--verify-only]\n";

function git(args: readonly string[], cwd: string): string {
  try {
    return execFileSync("git", args, {
      cwd,
      encoding: "utf8",
      stdio: ["ignore", "pipe", "pipe"],
    }).trim();
  } catch (error) {
    const stderr =
      typeof error === "object" &&
      error !== null &&
      "stderr" in error &&
      typeof error.stderr === "string"
        ? error.stderr.trim()
        : "";
    throw new Error(
      `git ${args.join(" ")} failed${stderr ? `: ${stderr}` : ""}`,
      { cause: error },
    );
  }
}

function gitSucceeds(args: readonly string[], cwd: string): boolean {
  try {
    execFileSync("git", args, {
      cwd,
      stdio: ["ignore", "ignore", "ignore"],
    });
    return true;
  } catch {
    return false;
  }
}

function verifyGitState(cwd: string, tag: string): string {
  const topLevel = git(["rev-parse", "--show-toplevel"], cwd);
  const status = git(["status", "--porcelain"], topLevel);
  if (status.length > 0) {
    throw new Error(
      `Git working tree must be clean before releasing ${tag}:\n${status}`,
    );
  }

  const head = git(["rev-parse", "HEAD"], topLevel);
  const remoteHeads = git(["ls-remote", "--heads", "origin"], topLevel);
  const remoteShas = remoteHeads
    .split("\n")
    .map((line) => line.split(/\s+/u)[0]?.trim() ?? "")
    .filter((sha) => sha.length > 0);
  const pushed = remoteShas.some(
    (sha) =>
      sha === head ||
      (gitSucceeds(["cat-file", "-e", `${sha}^{commit}`], topLevel) &&
        gitSucceeds(["merge-base", "--is-ancestor", head, sha], topLevel)),
  );
  if (!pushed) {
    throw new Error(
      `Current HEAD ${head} is not reachable from any known origin branch tip; run git fetch or git push before releasing ${tag}.`,
    );
  }

  if (
    gitSucceeds(
      ["rev-parse", "--verify", "--quiet", `refs/tags/${tag}`],
      topLevel,
    )
  ) {
    throw new Error(`Tag ${tag} already exists locally.`);
  }
  const remoteTag = git(
    ["ls-remote", "--tags", "origin", `refs/tags/${tag}`],
    topLevel,
  );
  if (remoteTag.length > 0) {
    throw new Error(`Tag ${tag} already exists on origin.`);
  }

  return head;
}

function runGh(args: readonly string[], cwd: string): Promise<void> {
  return new Promise<void>((complete, fail) => {
    const child = spawn("gh", args, { cwd, stdio: "inherit" });
    child.once("error", fail);
    child.once("close", (code, signal) => {
      if (code === 0) complete();
      else
        fail(
          new Error(
            `gh ${args[0] ?? ""} failed (${code !== null ? `exit ${code}` : `signal ${signal}`}).`,
          ),
        );
    });
  });
}

async function release(): Promise<void> {
  let parsed;
  try {
    parsed = parseArgs({
      allowPositionals: true,
      options: {
        tag: { type: "string" },
        prerelease: { type: "boolean", default: false },
        "verify-only": { type: "boolean", default: false },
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
  const tag = values.tag;
  if (positionals.length !== 1 || !tag) {
    process.stderr.write(usage);
    process.exitCode = 2;
    return;
  }
  if (!isValidSnapshotTag(tag)) {
    process.stderr.write(
      `Invalid snapshot tag "${tag}"; expected snapshot-YYYYMMDD or snapshot-YYYYMMDD-<N>.\n`,
    );
    process.exitCode = 2;
    return;
  }

  const bundleDirectory = path.resolve(positionals[0]!);
  const { notesPath, assetPaths } = await verifyReleaseBundle(
    bundleDirectory,
    tag,
  );
  if (values["verify-only"]) {
    process.stdout.write(`Verified release bundle for ${tag}\n`);
    return;
  }

  const cwd = process.cwd();
  const target = verifyGitState(cwd, tag);

  await runGh(
    [
      "release",
      "create",
      tag,
      "--target",
      target,
      "--title",
      tag,
      "--notes-file",
      notesPath,
      ...(values.prerelease ? ["--prerelease"] : []),
      ...assetPaths,
    ],
    cwd,
  );
}

try {
  await release();
} catch (error) {
  process.stderr.write(
    (error instanceof Error ? error.message : String(error)) + "\n",
  );
  process.exitCode = 1;
}
