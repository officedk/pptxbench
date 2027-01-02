import assert from "node:assert/strict";
import { spawnSync } from "node:child_process";
import {
  chmod,
  mkdir,
  mkdtemp,
  readFile,
  rm,
  writeFile,
} from "node:fs/promises";
import { tmpdir } from "node:os";
import path from "node:path";
import { test } from "node:test";
import { fileURLToPath } from "node:url";

import {
  inspectTaskGate,
  runTaskGate,
  type TaskGate,
  type TurboCommand,
} from "@pptxbench/tooling-config/task-gates";

const entryCommand = "node --conditions=source scripts/task-gates.ts";

type MockTurboScenario = {
  readonly query: string;
  readonly dryRuns?: Readonly<Record<string, string>>;
  readonly defaultDryRun?: string;
};

const mockTurboScript = `
const scenario = JSON.parse(process.argv[1]);
const args = process.argv.slice(2);
if (args[0] === "query") {
  process.stdout.write(scenario.query);
  process.exit(0);
}
if (args[0] === "run") {
  const tasks = args.slice(1, -1).join(",");
  const output = scenario.dryRuns?.[tasks] ?? scenario.defaultDryRun ?? JSON.stringify({ tasks: [] });
  process.stdout.write(output);
  process.exit(0);
}
process.stderr.write("Unexpected turbo command");
process.exit(1);
`;

function mockTurbo(scenario: MockTurboScenario): TurboCommand {
  return [process.execPath, "-e", mockTurboScript, JSON.stringify(scenario)];
}

function makeRootTasks(
  extraRootTasks: readonly Record<string, unknown>[] = [],
): readonly Record<string, unknown>[] {
  return [
    {
      name: "check",
      fullName: "//#check",
      tags: ["quality:entry"],
      script: `${entryCommand} check`,
      command: `${entryCommand} check`,
    },
    {
      name: "check:heavy",
      fullName: "//#check:heavy",
      tags: ["quality:entry"],
      script: `${entryCommand} check:heavy`,
      command: `${entryCommand} check:heavy`,
    },
    {
      name: "check:full",
      fullName: "//#check:full",
      tags: ["quality:entry"],
      script: `${entryCommand} check:full`,
      command: `${entryCommand} check:full`,
    },
    {
      name: "fix",
      fullName: "//#fix",
      tags: ["work:repair"],
      script: `${entryCommand} fix`,
      command: `${entryCommand} fix`,
    },
    {
      name: "boundaries",
      fullName: "//#boundaries",
      tags: ["quality:light"],
      script: "turbo boundaries",
      command: "turbo boundaries",
    },
    {
      name: "lint:fix",
      fullName: "//#lint:fix",
      tags: ["work:repair"],
      script: "oxlint --fix",
      command: "oxlint --fix",
    },
    ...extraRootTasks,
  ];
}

function makeQueryPayload(
  packages: readonly Record<string, unknown>[],
): string {
  return JSON.stringify({
    data: {
      packages: {
        items: packages,
      },
    },
  });
}

void test("inspectTaskGate plans ordered light, heavy, and repair layers while tracking conditional tasks", () => {
  const query = makeQueryPayload([
    {
      name: "//",
      tasks: { items: makeRootTasks() },
    },
    {
      name: "@pptxbench/tooling-config",
      tasks: {
        items: [
          {
            name: "build",
            fullName: "@pptxbench/tooling-config#build",
            tags: [],
            script: null,
            command: null,
          },
        ],
      },
    },
    {
      name: "@pptxbench/core",
      tasks: {
        items: [
          {
            name: "build",
            fullName: "@pptxbench/core#build",
            tags: ["work:preparation"],
            script: "tsc -p tsconfig.build.json",
            command: "tsc -p tsconfig.build.json",
          },
          {
            name: "test",
            fullName: "@pptxbench/core#test",
            tags: ["quality:light"],
            script: "node --conditions=source --test",
            command: "node --conditions=source --test",
          },
          {
            name: "test:dist",
            fullName: "@pptxbench/core#test:dist",
            tags: ["quality:heavy"],
            script: "node --test",
            command: "node --test",
          },
          {
            name: "verify:desktop",
            fullName: "@pptxbench/core#verify:desktop",
            tags: ["quality:conditional"],
            script: "node scripts/desktop.ts",
            command: "node scripts/desktop.ts",
          },
        ],
      },
    },
  ]);

  const gate: TaskGate = "check:full";
  const fullPlan = inspectTaskGate(
    gate,
    process.cwd(),
    entryCommand,
    mockTurbo({
      query,
      dryRuns: {
        "//#boundaries,@pptxbench/core#test": JSON.stringify({
          tasks: [
            { taskId: "//#boundaries" },
            { taskId: "@pptxbench/core#test" },
          ],
        }),
        "@pptxbench/core#test:dist": JSON.stringify({
          tasks: [
            { taskId: "@pptxbench/core#build" },
            { taskId: "@pptxbench/core#test:dist" },
          ],
        }),
      },
    }),
  );

  assert.deepEqual(fullPlan.diagnostics, []);
  assert.deepEqual(
    fullPlan.plans.map((plan) => ({
      role: plan.layer.role,
      tasks: plan.tasks.map((task) => task.fullName),
    })),
    [
      {
        role: "quality:light",
        tasks: ["//#boundaries", "@pptxbench/core#test"],
      },
      {
        role: "quality:heavy",
        tasks: ["@pptxbench/core#test:dist"],
      },
    ],
  );
  assert.deepEqual(
    fullPlan.conditionalTasks.map((task) => task.fullName),
    ["@pptxbench/core#verify:desktop"],
  );

  const fixPlan = inspectTaskGate(
    "fix",
    process.cwd(),
    entryCommand,
    mockTurbo({
      query,
      dryRuns: {
        "//#lint:fix": JSON.stringify({
          tasks: [{ taskId: "//#lint:fix" }],
        }),
      },
    }),
  );
  assert.deepEqual(fixPlan.diagnostics, []);
  assert.deepEqual(
    fixPlan.plans.map((plan) => ({
      role: plan.layer.role,
      tasks: plan.tasks.map((task) => task.fullName),
    })),
    [{ role: "work:repair", tasks: ["//#lint:fix"] }],
  );
});

void test("inspectTaskGate rejects malformed query payloads, miswired gates, invalid roles, and non-light/heavy verification tasks unless allowlisted", () => {
  const badJson = inspectTaskGate(
    "check",
    process.cwd(),
    entryCommand,
    mockTurbo({ query: "{broken" }),
  );
  assert.match(
    badJson.diagnostics[0] ?? "",
    /Turbo native task directory is not valid JSON/,
  );

  const missingPackages = inspectTaskGate(
    "check",
    process.cwd(),
    entryCommand,
    mockTurbo({ query: JSON.stringify({ data: {} }) }),
  );
  assert.match(missingPackages.diagnostics[0] ?? "", /missing packages\.items/);

  const query = makeQueryPayload([
    {
      name: "//",
      tasks: {
        items: [
          {
            name: "check",
            fullName: "//#check",
            tags: ["quality:light"],
            script: "tampered check",
            command: "tampered check",
          },
          {
            name: "check:heavy",
            fullName: "//#check:heavy",
            tags: ["quality:entry"],
            script: `${entryCommand} check:heavy`,
            command: `${entryCommand} check:heavy`,
          },
          {
            name: "check:full",
            fullName: "//#check:full",
            tags: ["quality:entry"],
            script: `${entryCommand} check:full`,
            command: `${entryCommand} check:full`,
          },
          {
            name: "boundaries",
            fullName: "//#boundaries",
            tags: ["work:on-demand"],
            script: "turbo boundaries",
            command: "turbo boundaries",
          },
        ],
      },
    },
    {
      name: "@pptxbench/core",
      tasks: {
        items: [
          {
            name: "build",
            fullName: "@pptxbench/core#build",
            tags: [],
            script: "tsc",
            command: "tsc",
          },
          {
            name: "typecheck",
            fullName: "@pptxbench/core#typecheck",
            tags: ["quality:light", "quality:heavy"],
            script: "tsc --noEmit",
            command: "tsc --noEmit",
          },
          {
            name: "format:check",
            fullName: "@pptxbench/core#format:check",
            tags: ["quality:bogus"],
            script: "oxfmt --list-different .",
            command: "oxfmt --list-different .",
          },
          {
            name: "lint",
            fullName: "@pptxbench/core#lint",
            tags: ["quality:entry"],
            script: "oxlint .",
            command: "oxlint .",
          },
          {
            name: "test",
            fullName: "@pptxbench/core#test",
            tags: ["work:on-demand"],
            script: "node --test",
            command: "node --test",
          },
          {
            name: "test:integration",
            fullName: "@pptxbench/core#test:integration",
            tags: ["quality:conditional"],
            script: "node --test",
            command: "node --test",
          },
          {
            name: "check:containers",
            fullName: "@pptxbench/core#check:containers",
            tags: ["quality:conditional"],
            script: "node scripts/containers.ts",
            command: "node scripts/containers.ts",
          },
        ],
      },
    },
  ]);

  const result = inspectTaskGate(
    "check",
    process.cwd(),
    entryCommand,
    mockTurbo({ query }),
    { conditionalVerificationTasks: ["@pptxbench/core#check:containers"] },
  );

  assert.ok(
    result.diagnostics.some((d) =>
      d.includes("//#check public gate entry is miswired"),
    ),
  );
  assert.ok(
    result.diagnostics.some((d) =>
      d.includes(
        "//#check is a public gate entry and must declare role quality:entry",
      ),
    ),
  );
  assert.ok(
    result.diagnostics.some((d) =>
      d.includes("Missing root public gate entry fix"),
    ),
  );
  assert.ok(
    result.diagnostics.some((d) =>
      d.includes("//#boundaries is a required verification task"),
    ),
  );
  assert.ok(
    result.diagnostics.some((d) =>
      d.includes("@pptxbench/core#build is missing a unique role tag"),
    ),
  );
  assert.ok(
    result.diagnostics.some((d) =>
      d.includes("@pptxbench/core#typecheck has multiple role tags"),
    ),
  );
  assert.ok(
    result.diagnostics.some((d) =>
      d.includes("@pptxbench/core#format:check uses unknown role tag"),
    ),
  );
  assert.ok(
    result.diagnostics.some((d) =>
      d.includes("@pptxbench/core#lint cannot use quality:entry"),
    ),
  );
  assert.ok(
    result.diagnostics.some((d) =>
      d.includes("@pptxbench/core#test is a required verification task"),
    ),
  );
  assert.ok(
    result.diagnostics.some((d) =>
      d.includes(
        "@pptxbench/core#test:integration is a required verification task",
      ),
    ),
  );
  assert.ok(
    !result.diagnostics.some((d) =>
      d.includes("@pptxbench/core#check:containers"),
    ),
  );
});

void test("inspectTaskGate accepts valid conditionalVerificationTasks and rejects duplicate, unknown, non-verification, or non-conditional exemptions", () => {
  const validQuery = makeQueryPayload([
    {
      name: "//",
      tasks: { items: makeRootTasks() },
    },
    {
      name: "@pptxbench/core",
      tasks: {
        items: [
          {
            name: "test",
            fullName: "@pptxbench/core#test",
            tags: ["quality:light"],
            script: "node --test",
            command: "node --test",
          },
          {
            name: "test:dist",
            fullName: "@pptxbench/core#test:dist",
            tags: ["quality:heavy"],
            script: "node --test",
            command: "node --test",
          },
          {
            name: "check:containers",
            fullName: "@pptxbench/core#check:containers",
            tags: ["quality:conditional"],
            script: "node scripts/containers.ts",
            command: "node scripts/containers.ts",
          },
          {
            name: "verify:desktop",
            fullName: "@pptxbench/core#verify:desktop",
            tags: ["quality:conditional"],
            script: "node scripts/desktop.ts",
            command: "node scripts/desktop.ts",
          },
        ],
      },
    },
  ]);

  const dryRuns = {
    "//#boundaries,@pptxbench/core#test": JSON.stringify({
      tasks: [{ taskId: "//#boundaries" }, { taskId: "@pptxbench/core#test" }],
    }),
  };

  const allowed = inspectTaskGate(
    "check",
    process.cwd(),
    entryCommand,
    mockTurbo({ query: validQuery, dryRuns }),
    { conditionalVerificationTasks: ["@pptxbench/core#check:containers"] },
  );
  assert.deepEqual(allowed.diagnostics, []);
  assert.deepEqual(
    allowed.conditionalTasks.map((task) => task.fullName),
    ["@pptxbench/core#check:containers", "@pptxbench/core#verify:desktop"],
  );

  const invalidAllowlist = inspectTaskGate(
    "check",
    process.cwd(),
    entryCommand,
    mockTurbo({ query: validQuery, dryRuns }),
    {
      conditionalVerificationTasks: [
        "@pptxbench/core#check:containers",
        "@pptxbench/core#check:containers",
        "@pptxbench/core#check:missing",
        "@pptxbench/core#verify:desktop",
        "//#check",
        "@pptxbench/core#test:dist",
      ],
    },
  );

  assert.ok(
    invalidAllowlist.diagnostics.some(
      (d) =>
        d.includes("conditionalVerificationTasks") &&
        d.includes("duplicate") &&
        d.includes("@pptxbench/core#check:containers"),
    ),
  );
  assert.ok(
    invalidAllowlist.diagnostics.some(
      (d) =>
        d.includes("conditionalVerificationTasks") &&
        d.includes("unknown task @pptxbench/core#check:missing"),
    ),
  );
  assert.ok(
    invalidAllowlist.diagnostics.some(
      (d) =>
        d.includes("conditionalVerificationTasks") &&
        d.includes("@pptxbench/core#verify:desktop") &&
        d.includes("not a required verification task"),
    ),
  );
  assert.ok(
    invalidAllowlist.diagnostics.some(
      (d) =>
        d.includes("conditionalVerificationTasks") &&
        d.includes("//#check") &&
        d.includes("not a required verification task"),
    ),
  );
  assert.ok(
    invalidAllowlist.diagnostics.some(
      (d) =>
        d.includes("conditionalVerificationTasks") &&
        d.includes("@pptxbench/core#test:dist") &&
        d.includes("must declare quality:conditional"),
    ),
  );
});

void test("inspectTaskGate enforces commandless role reachability, non-empty light check, and layer closure isolation", () => {
  const query = makeQueryPayload([
    {
      name: "//",
      tasks: { items: makeRootTasks() },
    },
    {
      name: "@pptxbench/core",
      tasks: {
        items: [
          {
            name: "aggregate",
            fullName: "@pptxbench/core#aggregate",
            tags: ["quality:light"],
            script: null,
            command: null,
          },
          {
            name: "build",
            fullName: "@pptxbench/core#build",
            tags: ["work:preparation"],
            script: "tsc -p tsconfig.build.json",
            command: "tsc -p tsconfig.build.json",
          },
          {
            name: "test:dist",
            fullName: "@pptxbench/core#test:dist",
            tags: ["quality:heavy"],
            script: "node --test",
            command: "node --test",
          },
          {
            name: "verify:desktop",
            fullName: "@pptxbench/core#verify:desktop",
            tags: ["quality:conditional"],
            script: "node scripts/desktop.ts",
            command: "node scripts/desktop.ts",
          },
          {
            name: "release",
            fullName: "@pptxbench/core#release",
            tags: ["work:release"],
            script: "node scripts/release.ts",
            command: "node scripts/release.ts",
          },
        ],
      },
    },
  ]);

  const badClosure = inspectTaskGate(
    "check",
    process.cwd(),
    entryCommand,
    mockTurbo({
      query,
      dryRuns: {
        "@pptxbench/core#aggregate": JSON.stringify({
          tasks: [{ taskId: "@pptxbench/core#aggregate" }],
        }),
        "//#boundaries,@pptxbench/core#aggregate": JSON.stringify({
          tasks: [
            { taskId: "//#boundaries" },
            { taskId: "@pptxbench/core#test:dist" },
            { taskId: "@pptxbench/core#verify:desktop" },
            { taskId: "@pptxbench/core#release" },
            { taskId: "//#check:heavy" },
            { taskId: "@pptxbench/core#ghost" },
          ],
        }),
      },
    }),
  );

  assert.ok(
    badClosure.diagnostics.some((d) =>
      d.includes(
        "@pptxbench/core#aggregate declares dangling role tag quality:light",
      ),
    ),
  );
  assert.ok(
    badClosure.diagnostics.some((d) =>
      d.includes("light check cannot transitively trigger heavy verification"),
    ),
  );
  assert.ok(
    badClosure.diagnostics.some((d) =>
      d.includes(
        "standard verification cannot transitively trigger conditional verification",
      ),
    ),
  );
  assert.ok(
    badClosure.diagnostics.some((d) =>
      d.includes("transitively triggering role work:release is not allowed"),
    ),
  );
  assert.ok(
    badClosure.diagnostics.some((d) =>
      d.includes("leaf tasks cannot depend on public aggregate gate entries"),
    ),
  );
  assert.ok(
    badClosure.diagnostics.some((d) =>
      d.includes("missing from the task directory"),
    ),
  );

  const emptyLight = inspectTaskGate(
    "check",
    process.cwd(),
    entryCommand,
    mockTurbo({
      query: makeQueryPayload([
        {
          name: "//",
          tasks: {
            items: makeRootTasks().filter((task) => task.name !== "boundaries"),
          },
        },
      ]),
    }),
  );
  assert.ok(
    emptyLight.diagnostics.some((d) =>
      d.includes("Light check selected no executable tasks"),
    ),
  );

  const heavyDependsOnLightAndPrep = inspectTaskGate(
    "check:heavy",
    process.cwd(),
    entryCommand,
    mockTurbo({
      query: makeQueryPayload([
        {
          name: "//",
          tasks: { items: makeRootTasks() },
        },
        {
          name: "@pptxbench/core",
          tasks: {
            items: [
              {
                name: "build",
                fullName: "@pptxbench/core#build",
                tags: ["work:preparation"],
                script: "tsc -p tsconfig.build.json",
                command: "tsc -p tsconfig.build.json",
              },
              {
                name: "test:dist",
                fullName: "@pptxbench/core#test:dist",
                tags: ["quality:heavy"],
                script: "node --test",
                command: "node --test",
              },
            ],
          },
        },
      ]),
      dryRuns: {
        "@pptxbench/core#test:dist": JSON.stringify({
          tasks: [
            { taskId: "//#boundaries" },
            { taskId: "@pptxbench/core#build" },
            { taskId: "@pptxbench/core#test:dist" },
          ],
        }),
      },
    }),
  );
  assert.deepEqual(heavyDependsOnLightAndPrep.diagnostics, []);
});

const fakeTurboBinaryScript = `
import { appendFileSync, existsSync, readFileSync } from "node:fs";
import path from "node:path";

const cwd = process.cwd();
const scenario = JSON.parse(readFileSync(path.join(cwd, "scenario.json"), "utf8"));
const args = process.argv.slice(2);

if (args[0] === "query") {
  process.stdout.write(scenario.query);
  process.exit(0);
}

if (args[0] === "run" && args.includes("--dry=json")) {
  const tasks = args.slice(1, -1).join(",");
  const output = scenario.dryRuns?.[tasks] ?? JSON.stringify({ tasks: [] });
  process.stdout.write(output);
  process.exit(0);
}

if (args[0] === "run") {
  const logPath = path.join(cwd, "runs.jsonl");
  const existing = existsSync(logPath)
    ? readFileSync(logPath, "utf8").trim().split("\\n").filter(Boolean)
    : [];
  const runIndex = existing.length;
  appendFileSync(logPath, JSON.stringify(args) + "\\n");
  const code = scenario.runExitCodes?.[runIndex] ?? 0;
  process.exit(code);
}

process.stderr.write("Unexpected turbo args: " + args.join(" "));
process.exit(1);
`;

async function readRecordedRuns(workspaceDir: string): Promise<string[][]> {
  try {
    const raw = await readFile(path.join(workspaceDir, "runs.jsonl"), "utf8");
    return raw
      .trim()
      .split("\n")
      .filter(Boolean)
      .map((line) => {
        const parsed: unknown = JSON.parse(line);
        return Array.isArray(parsed)
          ? parsed.filter((item): item is string => typeof item === "string")
          : [];
      });
  } catch {
    return [];
  }
}

void test("runTaskGate and CLI execute layers in order, stop and propagate exit codes on failure, and reject bad CLI usage", async () => {
  const workspaceDir = await mkdtemp(
    path.join(tmpdir(), "pptxbench-task-gates-"),
  );
  try {
    await writeFile(
      path.join(workspaceDir, "package.json"),
      JSON.stringify({ name: "fake-workspace", private: true }),
    );
    const binDir = path.join(workspaceDir, "node_modules", ".bin");
    await mkdir(binDir, { recursive: true });
    const turboBin = path.join(binDir, "turbo");
    await writeFile(
      turboBin,
      `#!${process.execPath}\n${fakeTurboBinaryScript}`,
    );
    await chmod(turboBin, 0o755);

    const validQuery = makeQueryPayload([
      {
        name: "//",
        tasks: { items: makeRootTasks() },
      },
      {
        name: "@pptxbench/core",
        tasks: {
          items: [
            {
              name: "build",
              fullName: "@pptxbench/core#build",
              tags: ["work:preparation"],
              script: "tsc -p tsconfig.build.json",
              command: "tsc -p tsconfig.build.json",
            },
            {
              name: "test",
              fullName: "@pptxbench/core#test",
              tags: ["quality:light"],
              script: "node --conditions=source --test",
              command: "node --conditions=source --test",
            },
            {
              name: "test:dist",
              fullName: "@pptxbench/core#test:dist",
              tags: ["quality:heavy"],
              script: "node --test",
              command: "node --test",
            },
          ],
        },
      },
    ]);
    const validDryRuns = {
      "//#boundaries,@pptxbench/core#test": JSON.stringify({
        tasks: [
          { taskId: "//#boundaries" },
          { taskId: "@pptxbench/core#test" },
        ],
      }),
      "@pptxbench/core#test:dist": JSON.stringify({
        tasks: [
          { taskId: "@pptxbench/core#build" },
          { taskId: "@pptxbench/core#test:dist" },
        ],
      }),
      "//#lint:fix": JSON.stringify({
        tasks: [{ taskId: "//#lint:fix" }],
      }),
    };

    const writeScenario = async (
      runExitCodes: readonly number[] = [],
      query = validQuery,
    ) => {
      await rm(path.join(workspaceDir, "runs.jsonl"), { force: true });
      await writeFile(
        path.join(workspaceDir, "scenario.json"),
        JSON.stringify({ query, dryRuns: validDryRuns, runExitCodes }),
      );
    };

    await writeScenario();
    assert.equal(
      await runTaskGate("check:full", workspaceDir, entryCommand),
      0,
    );
    assert.deepEqual(await readRecordedRuns(workspaceDir), [
      [
        "run",
        "//#boundaries",
        "@pptxbench/core#test",
        "--continue=dependencies-successful",
        "--output-logs=errors-only",
        "--log-order=grouped",
        "--log-prefix=task",
      ],
      [
        "run",
        "@pptxbench/core#test:dist",
        "--continue=dependencies-successful",
        "--output-logs=errors-only",
        "--log-order=grouped",
        "--log-prefix=task",
      ],
    ]);

    await writeScenario();
    assert.equal(await runTaskGate("fix", workspaceDir, entryCommand), 0);
    assert.deepEqual(await readRecordedRuns(workspaceDir), [
      [
        "run",
        "//#lint:fix",
        "--continue=dependencies-successful",
        "--output-logs=full",
        "--log-order=grouped",
        "--log-prefix=task",
      ],
    ]);

    await writeScenario([5]);
    assert.equal(
      await runTaskGate("check:full", workspaceDir, entryCommand),
      5,
    );
    assert.equal(
      (await readRecordedRuns(workspaceDir)).length,
      1,
      "Heavy layer must not run when light layer fails",
    );

    await writeScenario([0, 7]);
    assert.equal(
      await runTaskGate("check:full", workspaceDir, entryCommand),
      7,
    );
    assert.equal((await readRecordedRuns(workspaceDir)).length, 2);

    const cliPath = fileURLToPath(
      import.meta.resolve("@pptxbench/tooling-config/task-gates"),
    );

    await writeScenario(
      [],
      makeQueryPayload([{ name: "//", tasks: { items: [] } }]),
    );
    const invalidGraphCli = spawnSync(
      process.execPath,
      ["--conditions=source", cliPath, "check"],
      { cwd: workspaceDir, encoding: "utf8" },
    );
    assert.equal(invalidGraphCli.status, 1);
    assert.match(invalidGraphCli.stderr, /Missing root public gate entry/);
    assert.deepEqual(await readRecordedRuns(workspaceDir), []);

    const badCli = spawnSync(
      process.execPath,
      ["--conditions=source", cliPath, "check", "extra"],
      { cwd: workspaceDir, encoding: "utf8" },
    );
    assert.equal(badCli.status, 2);
    assert.match(badCli.stderr, /Usage:/);

    const unknownCli = spawnSync(
      process.execPath,
      ["--conditions=source", cliPath, "unknown"],
      { cwd: workspaceDir, encoding: "utf8" },
    );
    assert.equal(unknownCli.status, 2);
    assert.match(unknownCli.stderr, /Usage:/);

    await writeScenario([0, 9]);
    const failingCli = spawnSync(
      process.execPath,
      ["--conditions=source", cliPath, "check:full"],
      { cwd: workspaceDir, encoding: "utf8" },
    );
    assert.equal(failingCli.status, 9);
  } finally {
    await rm(workspaceDir, { recursive: true, force: true });
  }
});
