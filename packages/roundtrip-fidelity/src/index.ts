import { writeFile } from "node:fs/promises";
import path from "node:path";

import {
  matchParagraphs,
  probeOoxml,
  publishOutput,
  readInputTree,
} from "@pptxbench/core";

export async function compare(
  inputDirectory: string,
  outputDirectory: string,
): Promise<void> {
  await publishOutput(
    inputDirectory,
    outputDirectory,
    async (staging, source) => {
      const { files, inputSha256 } = await readInputTree(source);
      const manifest = JSON.parse(files.get("case.json")!.toString("utf8")) as {
        groups: Record<string, unknown>;
      };
      const { paragraphs, ...original } = await probeOoxml(
        files.get("source.pptx")!,
      );
      const groups = [];
      for (const id of Object.keys(manifest.groups)) {
        const { paragraphs: candidate, ...archive } = await probeOoxml(
          files.get(`candidates/${id}/rebuilt.pptx`)!,
        );
        groups.push({
          id,
          archive,
          paragraphMatch:
            paragraphs && candidate
              ? matchParagraphs(paragraphs, candidate)
              : null,
        });
      }
      await writeFile(
        path.join(staging, "report.json"),
        JSON.stringify({ inputSha256, source: original, groups }, null, 2) +
          "\n",
      );
    },
  );
}
