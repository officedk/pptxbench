import { compare } from "./index.ts";

const [input, output, ...extra] = process.argv.slice(2);
if (!input || !output || extra.length) {
  process.stderr.write("Usage: compare <input-dir> <output-dir>\n");
  process.exitCode = 2;
} else {
  try {
    await compare(input, output);
  } catch (error) {
    process.stderr.write(
      (error instanceof Error ? error.message : String(error)) + "\n",
    );
    process.exitCode = 1;
  }
}
