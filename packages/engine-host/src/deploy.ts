import { execFile } from "node:child_process";
import { readFile } from "node:fs/promises";

import { z } from "zod";

import { EngineHostError } from "./error.ts";
import type { EngineHostOptions, WindowsEngine } from "./index.ts";
import { connection, sshArguments } from "./ssh.ts";

const windows = new URL("../windows/", import.meta.url);
const installedAssets = [
  "daemon.ps1",
  "preflight.ps1",
  "presentation.ps1",
  "Desktop.cs",
];
const bootstrap = `
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$bundle = ConvertFrom-Json -InputObject ([Console]::In.ReadToEnd())
$script = [Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($bundle.deploy))
& ([ScriptBlock]::Create($script)) $bundle
`;

/** Explicitly install or update both interactive daemon tasks on the SSH host. */
export async function deployEngineHost(
  options: EngineHostOptions = {},
): Promise<{ engines: WindowsEngine[] }> {
  const settings = connection(options);
  const { options: args, target } = sshArguments(settings);
  if (settings.ports.powerpoint === settings.ports.wps) {
    throw new EngineHostError(
      "configuration",
      "Windows engine ports must be distinct.",
    );
  }
  const [deploy, assets] = await Promise.all([
    readFile(new URL("deploy.ps1", windows), "base64"),
    Promise.all(
      installedAssets.map(async (file) => [
        file,
        await readFile(new URL(file, windows), "base64"),
      ]),
    ),
  ]);
  const payload = JSON.stringify({
    deploy,
    assets: Object.fromEntries(assets),
    powerpointPort: settings.ports.powerpoint,
    wpsPort: settings.ports.wps,
  });
  const stdout = await new Promise<string>((resolve, reject) => {
    const child = execFile(
      "ssh",
      [
        ...args,
        "-T",
        "--",
        target,
        "powershell.exe",
        "-NoLogo",
        "-NoProfile",
        "-NonInteractive",
        "-EncodedCommand",
        Buffer.from(bootstrap, "utf16le").toString("base64"),
      ],
      { timeout: 150_000, encoding: "utf8" },
      (error, output, stderr) => {
        if (error) {
          reject(
            new EngineHostError(
              "deploy",
              "Could not deploy the Windows engine daemons.",
              {
                code: error.code,
                stderr: stderr.trim(),
                signal: error.signal,
              },
            ),
          );
        } else {
          resolve(output);
        }
      },
    );
    // SSH can close before accepting the bundle. The process error above supplies its diagnostics.
    child.stdin?.on("error", () => {});
    child.stdin?.end(payload);
  });
  try {
    return z
      .object({ engines: z.tuple([z.literal("powerpoint"), z.literal("wps")]) })
      .parse(JSON.parse(stdout));
  } catch {
    throw new EngineHostError(
      "deploy",
      "The Windows daemon installer returned an unexpected response.",
    );
  }
}
