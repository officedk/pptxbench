import { stat } from "node:fs/promises";
import { resolve } from "node:path";

/** Resolve a packaged SDK file before starting a collection environment. */
export async function resolveArtifact(input: string): Promise<string> {
  const source = resolve(input);
  if (!source.endsWith(".tgz") || !(await stat(source)).isFile())
    throw new Error(`Expected a .tgz artifact: ${source}`);
  return source;
}
