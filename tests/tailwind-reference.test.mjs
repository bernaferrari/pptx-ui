import test from "node:test";
import { execFile } from "node:child_process";
import { promisify } from "node:util";

const run = promisify(execFile);

test("the generated Tailwind utility reference matches the compiler", async () => {
  await run(process.execPath, ["scripts/tailwind-reference.ts", "--check"]);
});
