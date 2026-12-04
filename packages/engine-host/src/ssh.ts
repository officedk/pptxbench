import { spawn, type ChildProcess } from "node:child_process";
import { once } from "node:events";
import { connect, createServer } from "node:net";
import { setTimeout as delay } from "node:timers/promises";

import { EngineHostError } from "./error.ts";
import type { EngineHostOptions, WindowsEngine } from "./index.ts";

const engines = ["powerpoint", "wps"] as const;

interface Connection {
  endpoint: URL;
  key: string | undefined;
  ports: Record<WindowsEngine, number>;
}

export function connection(options: EngineHostOptions): Connection {
  const value = options.endpoint ?? process.env.PPTX_ENGINE_HOST;
  let endpoint: URL;
  try {
    endpoint = new URL(value ?? "");
  } catch {
    throw new EngineHostError(
      "configuration",
      "Set PPTX_ENGINE_HOST or supply a valid endpoint URL.",
    );
  }
  const http =
    endpoint.protocol === "http:" &&
    endpoint.hostname === "127.0.0.1" &&
    !endpoint.username;
  const ssh =
    endpoint.protocol === "ssh:" &&
    endpoint.hostname &&
    !endpoint.hostname.startsWith("-");
  if (
    (!http && !ssh) ||
    endpoint.password ||
    endpoint.search ||
    endpoint.hash ||
    !["", "/"].includes(endpoint.pathname)
  ) {
    throw new EngineHostError(
      "configuration",
      "Use a 127.0.0.1 HTTP URL or an SSH host URL.",
    );
  }
  if (endpoint.port) port(endpoint.port);
  const sshUser = decodeURIComponent(endpoint.username);
  if (ssh && /\p{Cc}/u.test(sshUser)) {
    throw new EngineHostError(
      "configuration",
      "The SSH user contains an invalid character.",
    );
  }
  return {
    endpoint,
    key: options.sshKey ?? process.env.PPTX_ENGINE_SSH_KEY,
    ports: {
      powerpoint: port(
        options.ports?.powerpoint ??
          process.env.PPTX_ENGINE_POWERPOINT_PORT ??
          49321,
      ),
      wps: port(
        options.ports?.wps ?? process.env.PPTX_ENGINE_WPS_PORT ?? 49322,
      ),
    },
  };
}

export function sshArguments(
  { endpoint, key }: Connection,
  command: "ssh" | "scp" = "ssh",
): {
  options: string[];
  target: string;
} {
  if (endpoint.protocol !== "ssh:") {
    throw new EngineHostError(
      "configuration",
      "This command requires an SSH endpoint.",
    );
  }
  const options = [
    "-o",
    "BatchMode=yes",
    "-o",
    "StrictHostKeyChecking=yes",
    "-o",
    "ConnectTimeout=10",
  ];
  if (key) options.push("-i", key);
  if (endpoint.port)
    options.push(command === "ssh" ? "-p" : "-P", endpoint.port);
  if (endpoint.username) {
    const user = decodeURIComponent(endpoint.username);
    if (command === "ssh") options.push("-l", user);
    else options.push("-o", `User=${user}`);
  }
  return { options, target: endpoint.hostname.replace(/^\[|\]$/g, "") };
}

export class SshTunnel {
  readonly #settings: Connection;
  #child: ChildProcess | undefined;
  #connecting: Promise<Record<WindowsEngine, number>> | undefined;
  #disposed = false;

  constructor(settings: Connection) {
    this.#settings = settings;
  }

  async endpoint(engine: WindowsEngine): Promise<URL> {
    this.#connecting ??= this.#start().catch((error: unknown) => {
      this.#connecting = undefined;
      throw error;
    });
    const ports = await this.#connecting;
    return new URL(`http://127.0.0.1:${ports[engine]}`);
  }

  dispose(): void {
    this.#disposed = true;
    this.#child?.kill();
  }

  async #start(): Promise<Record<WindowsEngine, number>> {
    const ports = await reservePorts();
    if (this.#disposed)
      throw new EngineHostError(
        "disposed",
        "The engine host client is closed.",
      );
    const { options, target } = sshArguments(this.#settings);
    for (const engine of engines) {
      options.push(
        "-L",
        `127.0.0.1:${ports[engine]}:127.0.0.1:${this.#settings.ports[engine]}`,
      );
    }
    const child = spawn(
      "ssh",
      [
        ...options,
        "-N",
        "-T",
        "-S",
        "none",
        "-o",
        "ExitOnForwardFailure=yes",
        "-o",
        "ServerAliveInterval=15",
        "-o",
        "ServerAliveCountMax=2",
        "--",
        target,
      ],
      { stdio: ["ignore", "ignore", "pipe"] },
    );
    this.#child = child;
    let stderr = "";
    child.stderr?.setEncoding("utf8").on("data", (chunk: string) => {
      stderr = (stderr + chunk).slice(-4096);
    });
    const exited = new Promise<never>((_resolve, reject) => {
      child.once("error", (error) =>
        reject(
          new EngineHostError("ssh", "Cannot start SSH.", {
            cause: error.message,
          }),
        ),
      );
      child.once("close", (code, signal) => {
        this.#child = undefined;
        this.#connecting = undefined;
        reject(
          new EngineHostError("ssh", "The SSH tunnel closed.", {
            code,
            signal,
            stderr: stderr.trim(),
          }),
        );
      });
    });
    const abort = new AbortController();
    try {
      await Promise.race([
        exited,
        waitForPorts(Object.values(ports), abort.signal),
      ]);
      return ports;
    } catch (error) {
      child.kill();
      throw error;
    } finally {
      abort.abort();
    }
  }
}

function port(value: string | number): number {
  const parsed = Number(value);
  if (!Number.isInteger(parsed) || parsed < 1 || parsed > 65535) {
    throw new EngineHostError(
      "configuration",
      "Ports must be integers from 1 to 65535.",
    );
  }
  return parsed;
}

async function reservePorts(): Promise<Record<WindowsEngine, number>> {
  const sockets = engines.map(() => createServer().listen(0, "127.0.0.1"));
  try {
    await Promise.all(sockets.map((socket) => once(socket, "listening")));
    const addresses = sockets.map((socket) => socket.address());
    const [powerpoint, wps] = addresses;
    if (
      !powerpoint ||
      typeof powerpoint === "string" ||
      !wps ||
      typeof wps === "string"
    ) {
      throw new EngineHostError(
        "ssh",
        "Cannot reserve local SSH forwarding ports.",
      );
    }
    return { powerpoint: powerpoint.port, wps: wps.port };
  } finally {
    // OpenSSH takes over these loopback ports when it starts the local forwards.
    await Promise.all(
      sockets.map(
        (socket) =>
          new Promise<void>((resolve) => socket.close(() => resolve())),
      ),
    );
  }
}

async function waitForPorts(
  ports: number[],
  signal: AbortSignal,
): Promise<void> {
  const deadline = Date.now() + 12_000;
  while (Date.now() < deadline) {
    const ready = await Promise.all(
      ports.map(
        (port) =>
          new Promise<boolean>((resolve) => {
            const socket = connect({ host: "127.0.0.1", port });
            socket.once("error", () => resolve(false));
            socket.once("connect", () => {
              socket.destroy();
              resolve(true);
            });
          }),
      ),
    );
    if (ready.every(Boolean)) return;
    await delay(50, undefined, { signal });
  }
  throw new EngineHostError(
    "ssh",
    "Timed out waiting for the SSH forwarding ports.",
  );
}
