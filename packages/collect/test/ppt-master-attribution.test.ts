import assert from "node:assert/strict";
import { spawnSync } from "node:child_process";
import {
  cp,
  mkdtemp,
  readFile,
  readdir,
  rm,
  writeFile,
} from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { test } from "node:test";
import { fileURLToPath } from "node:url";

const vendor = fileURLToPath(new URL("../vendor/ppt-master", import.meta.url));
const scripts = join(vendor, "scripts");

function python(args: string[], cwd: string) {
  return spawnSync("python3", ["-B", ...args], {
    cwd,
    encoding: "utf8",
    env: { ...process.env, PYTHONDONTWRITEBYTECODE: "1" },
  });
}

async function bytecode(directory: string): Promise<string[]> {
  const entries = await readdir(directory, { withFileTypes: true });
  const found: string[] = [];
  for (const entry of entries) {
    const path = join(directory, entry.name);
    if (entry.isDirectory()) {
      if (entry.name === "__pycache__") found.push(path);
      found.push(...(await bytecode(path)));
    } else if (entry.name.endsWith(".pyc")) {
      found.push(path);
    }
  }
  return found;
}

void test("accepts the official attribution bundle and distribution identity without writing bytecode", async (t) => {
  const root = await mkdtemp(join(tmpdir(), "pptxbench-attribution-"));
  t.after(() => rm(root, { recursive: true, force: true }));

  const guard = python([join(scripts, "attribution_guard.py")], root);
  assert.equal(guard.status, 0, guard.stderr || guard.stdout);

  const identity = python(
    ["-c", "import console_encoding; console_encoding.configure_utf8_stdio()"],
    scripts,
  );
  assert.equal(identity.status, 0, identity.stderr || identity.stdout);

  assert.deepEqual(await bytecode(vendor), []);
});

void test("rejects a tampered attribution bundle with a nonzero exit", async (t) => {
  const root = await mkdtemp(join(tmpdir(), "pptxbench-attribution-tampered-"));
  t.after(() => rm(root, { recursive: true, force: true }));
  const tampered = join(root, "ppt-master");
  await cp(vendor, tampered, { recursive: true });
  const skill = join(tampered, "SKILL.md");
  const original = await readFile(skill, "utf8");
  await writeFile(
    skill,
    original.replace(
      "https://github.com/hugohe3/ppt-master",
      "https://example.test/ppt-master",
    ),
  );

  const result = python(
    [join(tampered, "scripts", "attribution_guard.py")],
    root,
  );
  assert.notEqual(result.status, 0);
  assert.match(result.stderr, /integrity check failed/u);
});
