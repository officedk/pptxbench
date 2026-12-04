import { compare, compareSuite } from "./index.ts";

const args = process.argv.slice(2);
const suite = args[0] === "--suite";
const [input, output, ...extra] = suite ? args.slice(1) : args;
if (!input || !output || extra.length) {
  process.stderr.write("Usage: compare [--suite] <input-dir> <output-dir>\n");
  process.exitCode = 2;
} else {
  try {
    const score = suite ? compareSuite : compare;
    await score(input, output);
  } catch (error) {
    process.stderr.write(
      (error instanceof Error ? error.message : String(error)) + "\n",
    );
    process.exitCode = 1;
  }
}
