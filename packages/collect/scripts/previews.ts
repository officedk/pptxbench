import { open, readdir } from "node:fs/promises";
import { join } from "node:path";

import { workflowSize, type WorkflowSample } from "../src/workflow.ts";

/** Verify the PNG page selection and dimensions from the written preview files. */
export async function verifyPreviews(
  output: string,
  expected: readonly number[],
): Promise<WorkflowSample["artifacts"]["pages"]> {
  const pages = [];
  for (const file of await readdir(output)) {
    if (!file.endsWith(".png")) continue;
    const page = Number(/^page-(\d+)\.png$/u.exec(file)?.[1]);
    const fileHandle = await open(join(output, file));
    const header = Buffer.alloc(24);
    try {
      await fileHandle.read(header);
    } finally {
      await fileHandle.close();
    }
    if (
      header.subarray(0, 8).compare(Buffer.from("89504e470d0a1a0a", "hex")) !==
        0 ||
      header.toString("ascii", 12, 16) !== "IHDR"
    )
      throw new Error(`Invalid PNG header: ${file}`);
    const width = header.readUInt32BE(16);
    const height = header.readUInt32BE(20);
    if (width !== workflowSize.width || height !== workflowSize.height)
      throw new Error(`Unexpected PNG size for ${file}: ${width} x ${height}`);
    pages.push({ page, width, height });
  }
  pages.sort((a, b) => a.page - b.page);
  if (
    pages.length !== expected.length ||
    pages.some(({ page }, index) => page !== expected[index])
  )
    throw new Error(
      `Unexpected rendered page selection: ${JSON.stringify(pages)}`,
    );
  return pages;
}
