import childProcess from "node:child_process";
import { syncBuiltinESMExports } from "node:module";
import { join } from "node:path";
import { promisify } from "node:util";

export const commandFixturesVariable = "PPTXBENCH_ENGINE_HOST_TEST_COMMANDS";
export const commandFixturesPreload = ["--import", import.meta.url] as const;

const commands = new Set(["ssh", "scp", "soffice"]);

// Keep the real subprocess and its stdio and exit behavior. Running the
// fixture with Node also works on hosts without POSIX executable scripts.
function withFixtures<T extends (...args: never[]) => unknown>(command: T): T {
  return ((...args: Parameters<T>) => {
    const [file, arguments_, ...options]: unknown[] = args;
    const directory = process.env[commandFixturesVariable];
    if (
      directory &&
      typeof file === "string" &&
      commands.has(file) &&
      Array.isArray(arguments_)
    ) {
      return Reflect.apply(command, undefined, [
        process.execPath,
        [join(directory, `${file}.cjs`), ...arguments_],
        ...options,
      ]);
    }
    return Reflect.apply(command, undefined, args);
  }) as T;
}

const execFile = withFixtures(childProcess.execFile);
Object.defineProperty(execFile, promisify.custom, {
  value: withFixtures(promisify(childProcess.execFile)),
});
childProcess.spawn = withFixtures(childProcess.spawn);
childProcess.execFile = execFile;
syncBuiltinESMExports();
