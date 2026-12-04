import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import {
  mkdtemp,
  mkdir,
  writeFile,
  rm,
  rename,
  utimes,
} from "node:fs/promises";
import { tmpdir } from "node:os";
import path from "node:path";
import { test } from "node:test";

import { readInput } from "@pptxbench/render-consistency";
import sharp from "sharp";

void test("reads original page numbers, white-backs transparency and hashes the entire package", async (t) => {
  const dir = await mkdtemp(path.join(tmpdir(), "pptxbench-input-"));
  t.after(() => rm(dir, { recursive: true, force: true }));
  let root = path.join(dir, "before");
  await mkdir(path.join(root, "renders/a"), { recursive: true });
  const png = await sharp(Buffer.from([0, 0, 0, 0]), {
    raw: { width: 1, height: 1, channels: 4 },
  })
    .png()
    .toBuffer();
  const files = {
    "case.json": Buffer.from(
      JSON.stringify({
        case: "Sample",
        pages: [1, { page: 3, tags: ["text", "layout"] }],
        size: { width: 1, height: 1 },
        groups: {
          a: { name: "A", version: "1" },
          b: { name: "B", version: "2" },
        },
      }),
    ),
    "renders/a/1.png": png,
    "source.pptx": Buffer.from([1]),
  };
  const expected = createHash("sha256");
  for (const [name, bytes] of Object.entries(files)) {
    await writeFile(path.join(root, name), bytes);
    for (const field of [Buffer.from(name), bytes]) {
      const prefix = Buffer.alloc(8);
      prefix.writeBigUInt64BE(BigInt(field.length));
      expected.update(prefix).update(field);
    }
  }
  const input = await readInput(root);
  assert.equal(input.digest, expected.digest("hex"));
  assert.deepEqual(input.pages, [1, 3]);
  assert.deepEqual(input.pageTags, { 3: ["text", "layout"] });
  const image = input.groups[0]!.images.get(1)!;
  assert.equal(image.status, "ok");
  if (image.status === "ok") assert.deepEqual([...image.rgb], [255, 255, 255]);
  assert.equal(input.groups[0]!.images.get(3)?.status, "missing");
  // One opaque linear-light gray pixel, RGB 128 with a PNG gAMA value of 1.
  const linear = path.join(root, "renders/a/3.png");
  await writeFile(
    linear,
    Buffer.from(
      "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAABGdBTUEAAYagMeiWXwAAAA1JREFUeAFjaGho+A8ABYQCgH695dQAAAAASUVORK5CYII=",
      "base64",
    ),
  );
  const gray = (await readInput(root)).groups[0]!.images.get(3)!;
  assert.equal(gray.status, "ok");
  if (gray.status === "ok") assert.deepEqual([...gray.rgb], [188, 188, 188]);
  const p3 = await sharp(Buffer.from([255, 0, 0]), {
    raw: { width: 1, height: 1, channels: 3 },
  })
    .withIccProfile("p3")
    .png()
    .toBuffer();
  assert.notDeepEqual(
    await sharp(p3, { ignoreIcc: true }).raw().toBuffer(),
    Buffer.from([255, 0, 0]),
  );
  await writeFile(linear, p3);
  const red = (await readInput(root)).groups[0]!.images.get(3)!;
  assert.equal(red.status, "ok");
  if (red.status === "ok") assert.deepEqual([...red.rgb], [255, 0, 0]);
  await writeFile(linear, png.subarray(0, png.length - 12));
  assert.equal(
    (await readInput(root)).groups[0]!.images.get(3)?.status,
    "invalid-png",
  );
  await rm(linear);
  await rename(root, path.join(dir, "after"));
  root = path.join(dir, "after");
  await utimes(path.join(root, "source.pptx"), new Date(0), new Date(0));
  assert.equal((await readInput(root)).digest, input.digest);
  await writeFile(path.join(root, "extra"), "extra");
  assert.notEqual((await readInput(root)).digest, input.digest);
  await rm(path.join(root, "source.pptx"));
  await assert.rejects(readInput(root), /source\.pptx/);
});
