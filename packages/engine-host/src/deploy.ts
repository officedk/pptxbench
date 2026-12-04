import { execFile } from "node:child_process";
import { randomUUID } from "node:crypto";
import { mkdtemp, readFile, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { promisify } from "node:util";

import { z } from "zod";

import { EngineHostError } from "./error.ts";
import type { EngineHostOptions, WindowsEngine } from "./index.ts";
import { connection, sshArguments } from "./ssh.ts";

const windows = new URL("../windows/", import.meta.url);
const installedAssets = [
  "daemon.ps1",
  "preflight.ps1",
  "presentation.ps1",
  "wps-display.ps1",
  "Desktop.cs",
];

/** Explicitly install or update both interactive daemon tasks on the SSH host. */
export async function deployEngineHost(
  options: EngineHostOptions = {},
): Promise<{ engines: WindowsEngine[] }> {
  const settings = connection(options);
  const ssh = sshArguments(settings);
  const scp = sshArguments(settings, "scp");
  if (settings.ports.powerpoint === settings.ports.wps) {
    throw new EngineHostError(
      "configuration",
      "Windows engine ports must be distinct.",
    );
  }
  const run = promisify(execFile);
  const remote = async (script: string, timeout: number): Promise<string> => {
    const command = `$ErrorActionPreference = 'Stop'; [Console]::OutputEncoding = [Text.Encoding]::UTF8; ${script}`;
    const { stdout } = await run(
      "ssh",
      [
        ...ssh.options,
        "-T",
        "-n",
        "--",
        ssh.target,
        "powershell.exe",
        "-NoLogo",
        "-NoProfile",
        "-NonInteractive",
        "-EncodedCommand",
        Buffer.from(command, "utf16le").toString("base64"),
      ],
      { timeout },
    );
    return stdout.trim();
  };
  const [deploy, assets] = await Promise.all([
    readFile(new URL("deploy.ps1", windows), "base64"),
    Promise.all(
      installedAssets.map(async (file) => [
        file,
        await readFile(new URL(file, windows), "base64"),
      ]),
    ),
  ]);
  const directory = await mkdtemp(join(tmpdir(), "pptxbench-engine-host-"));
  const fileName = `pptxbench-engine-host-${randomUUID()}.json`;
  const local = join(directory, fileName);
  let staged: string | undefined;
  try {
    await writeFile(
      local,
      JSON.stringify({
        deploy,
        assets: Object.fromEntries(assets),
        powerpointPort: settings.ports.powerpoint,
        wpsPort: settings.ports.wps,
      }),
    );
    const temp = await remote(
      "[Console]::WriteLine([IO.Path]::GetTempPath())",
      20_000,
    );
    if (!/^[A-Z]:\\[^\r\n]*\\$/i.test(temp)) {
      throw new Error(
        "The Windows SSH shell did not report an absolute temporary directory.",
      );
    }
    const remotePath = temp + fileName;
    staged = `'${remotePath.replaceAll("'", "''")}'`;
    const scpHost = scp.target.includes(":") ? `[${scp.target}]` : scp.target;
    await run(
      "scp",
      [
        ...scp.options,
        "-q",
        "--",
        local,
        `${scpHost}:${remotePath.replaceAll("\\", "/")}`,
      ],
      {
        timeout: 30_000,
      },
    );
    const stdout = await remote(
      `
$file = ${staged}
try {
    $bundle = ConvertFrom-Json -InputObject ([IO.File]::ReadAllText($file))
    $script = [Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($bundle.deploy))
    & ([ScriptBlock]::Create($script)) $bundle
} finally {
    Remove-Item -LiteralPath $file -Force -ErrorAction SilentlyContinue
}
`,
      135_000,
    );
    staged = undefined;
    return z
      .object({ engines: z.tuple([z.literal("powerpoint"), z.literal("wps")]) })
      .parse(JSON.parse(stdout));
  } catch (error) {
    if (staged) {
      await remote(
        `Remove-Item -LiteralPath ${staged} -Force -ErrorAction SilentlyContinue`,
        15_000,
      ).catch(() => undefined);
    }
    const stderr =
      typeof error === "object" && error && "stderr" in error
        ? String(error.stderr).trim()
        : "";
    throw new EngineHostError(
      "deploy",
      "Could not deploy the Windows engine daemons.",
      {
        cause:
          stderr || (error instanceof Error ? error.message : String(error)),
      },
    );
  } finally {
    await rm(directory, { recursive: true, force: true });
  }
}
