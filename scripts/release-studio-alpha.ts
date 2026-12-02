import { spawn } from "node:child_process";
import { mkdir, writeFile } from "node:fs/promises";
import { arch, platform } from "node:os";
import { resolve } from "node:path";
import { fileURLToPath } from "node:url";

const root = resolve(fileURLToPath(new URL("..", import.meta.url)));
const startedAt = new Date().toISOString();
const completed: string[] = [];

const gates = Object.freeze([
  Object.freeze({ name: "documentation", args: ["docs:check"] }),
  Object.freeze({ name: "compiler, viewer, and visual verification", args: ["verify:full"] }),
  Object.freeze({ name: "production dependency audit", args: ["security:audit"] }),
  // Preview tests wait on a DOM and a compiler response. Run one DOM worker at a time in the release gate.
  Object.freeze({ name: "Studio unit tests", args: ["--dir", "website", "test", "--maxWorkers=1"] }),
  Object.freeze({ name: "Studio browser tests", args: ["--dir", "website", "test:e2e"] }),
  Object.freeze({ name: "real Studio artifact smoke", args: ["studio:smoke"] }),
  Object.freeze({ name: "Studio performance budgets", args: ["benchmark:studio"] }),
  Object.freeze({ name: "packed-package clean consumer", args: ["package:smoke"] }),
]);

function runPnpm(args: readonly string[]) {
  return new Promise<void>((resolveRun, rejectRun) => {
    const child = spawn("pnpm", args, {
      cwd: root,
      env: process.env,
      stdio: "inherit",
    });
    child.once("error", rejectRun);
    child.once("exit", (code, signal) => {
      if (code === 0) resolveRun();
      else
        rejectRun(
          new Error(
            `pnpm ${args.join(" ")} failed${signal ? ` with signal ${signal}` : ` with exit code ${code ?? "unknown"}`}.`,
          ),
        );
    });
  });
}

async function writeEvidence(ok: boolean, failedGate?: string) {
  await mkdir(resolve(root, "artifacts"), { recursive: true });
  const evidence = {
    schemaVersion: 1,
    ok,
    startedAt,
    finishedAt: new Date().toISOString(),
    runtime: { node: process.version, platform: platform(), arch: arch() },
    completedGates: completed,
    ...(failedGate === undefined ? {} : { failedGate }),
  };
  const output = resolve(root, "artifacts/studio-alpha-release-check.json");
  await writeFile(output, `${JSON.stringify(evidence, null, 2)}\n`, "utf8");
  return output;
}

let activeGate;
try {
  for (const gate of gates) {
    activeGate = gate.name;
    console.log(`\n[release] ${gate.name}`);
    await runPnpm(gate.args);
    completed.push(gate.name);
  }
  const output = await writeEvidence(true);
  console.log(`\nStudio alpha release check passed. Evidence: ${output}`);
} catch (error) {
  const output = await writeEvidence(false, activeGate ?? "startup");
  console.error(`\nStudio alpha release check failed. Evidence: ${output}`);
  throw error;
}
