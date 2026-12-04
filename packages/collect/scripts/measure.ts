import { execFile, fork, type ChildProcess } from "node:child_process";
import { readFileSync, readdirSync } from "node:fs";
import { mkdtemp, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { setTimeout } from "node:timers";
import { promisify } from "node:util";

import type { WorkflowRun, WorkflowSample } from "../src/workflow.ts";
import { verifyPreviews } from "./previews.ts";
import { createProject } from "./project.ts";
import type { CompletedRound, Round, RoundResult } from "./workflow-worker.ts";

const exec = promisify(execFile);
const worker = new URL("workflow-worker.ts", import.meta.url);
export const rssIntervalMs = 10;

function treeRss(root: number): number {
  const tree = new Map<number, { pid: number; bytes: number }[]>();
  for (const item of readdirSync("/proc")) {
    if (!/^\d+$/u.test(item)) continue;
    try {
      const status = readFileSync(`/proc/${item}/status`, "utf8");
      const parent = Number(/^PPid:\s+(\d+)/mu.exec(status)?.[1]);
      const bytes =
        Number(/^VmRSS:\s+(\d+) kB/mu.exec(status)?.[1] ?? 0) * 1024;
      const children = tree.get(parent) ?? [];
      children.push({ pid: Number(item), bytes });
      tree.set(parent, children);
    } catch (error) {
      // A short-lived process can exit between directory listing and status read.
      const code = (error as NodeJS.ErrnoException).code;
      if (code !== "ENOENT" && code !== "ESRCH") throw error;
    }
  }
  function sum(pid: number): number {
    return (tree.get(pid) ?? []).reduce(
      (total, child) => total + child.bytes + sum(child.pid),
      0,
    );
  }
  for (const children of tree.values()) {
    const process = children.find(({ pid }) => pid === root);
    if (process) return process.bytes + sum(root);
  }
  return 0;
}

function newWorker(): ChildProcess {
  return fork(worker, { stdio: ["ignore", "ignore", "inherit", "ipc"] });
}

function request(process: ChildProcess, round: Round): Promise<CompletedRound> {
  return new Promise((resolve, reject) => {
    const timer = setTimeout(
      () => finish(new Error("Workflow round timed out")),
      300_000,
    );
    function finish(error?: Error, completed?: CompletedRound): void {
      clearTimeout(timer);
      process.off("message", onMessage);
      process.off("exit", onExit);
      process.off("error", finish);
      if (error) reject(error);
      else resolve(completed!);
    }
    function onExit(code: number | null, signal: NodeJS.Signals | null): void {
      finish(new Error(`Workflow worker exited early: ${code ?? signal}`));
    }
    function onMessage(result: RoundResult): void {
      if ("error" in result) finish(new Error(result.error));
      else finish(undefined, result);
    }
    process.once("message", onMessage);
    process.once("exit", onExit);
    process.once("error", finish);
    process.send(round, undefined, undefined, (error) => {
      if (error) finish(error);
    });
  });
}

async function artifacts(
  round: Round,
  inspectedPages: CompletedRound["inspectedPages"],
): Promise<WorkflowSample["artifacts"]> {
  const deck = join(round.output, "deck.pptx");
  const { stdout } = await exec("python", [
    "-c",
    `
from zipfile import ZipFile
from xml.etree import ElementTree as ET
import sys
ns = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
with ZipFile(sys.argv[1]) as archive:
    root = ET.fromstring(archive.read("ppt/presentation.xml"))
    size = root.find(ns + "sldSz")
    print(len(root.find(ns + "sldIdLst")), size.attrib["cx"], size.attrib["cy"])
`,
    deck,
  ]);
  const [slideCount, widthEmu, heightEmu] = stdout
    .trim()
    .split(" ")
    .map(Number);
  if (
    slideCount !== round.run.slideCount ||
    widthEmu !== 12_192_000 ||
    heightEmu !== 6_858_000
  )
    throw new Error(`Unexpected PPTX size or page count: ${stdout.trim()}`);

  return {
    slideCount,
    pages:
      inspectedPages ?? (await verifyPreviews(round.output, round.run.pages)),
  };
}

export async function measure(run: WorkflowRun): Promise<WorkflowSample[]> {
  const root = await mkdtemp(join(tmpdir(), "pptxbench-workflow-"));
  const project = join(root, "project.json");
  await writeFile(project, JSON.stringify(createProject(run)));
  const shared = run.mode === "warm" ? newWorker() : undefined;
  const samples: WorkflowSample[] = [];
  try {
    for (let index = 0; index < run.warmupRuns + run.sampleRuns; index++) {
      const output = await mkdtemp(join(root, "run-"));
      const round = { project, output, run };
      const start = process.hrtime.bigint();
      const child = shared ?? newWorker();
      const pid = child.pid!;
      let peakRssBytes = treeRss(pid);
      const monitor = setInterval(() => {
        peakRssBytes = Math.max(peakRssBytes, treeRss(pid));
      }, rssIntervalMs);
      try {
        const { phases, inspectedPages } = await request(child, round);
        const totalNs = Number(process.hrtime.bigint() - start);
        peakRssBytes = Math.max(peakRssBytes, treeRss(pid));
        clearInterval(monitor);
        const result = await artifacts(round, inspectedPages);
        if (index >= run.warmupRuns) {
          samples.push({ phases, totalNs, peakRssBytes, artifacts: result });
        }
      } finally {
        clearInterval(monitor);
        if (!shared) child.kill();
        await rm(output, { recursive: true, force: true });
      }
    }
  } finally {
    shared?.kill();
    await rm(root, { recursive: true, force: true });
  }
  return samples;
}
