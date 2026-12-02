import { spawn } from "node:child_process";
import process from "node:process";
import { startStudioServer } from "@pptx-ui/cli";

const viteHost = "127.0.0.1";
const parsedPort = Number.parseInt(process.env.PPTX_UI_WEBSITE_PORT ?? "5173", 10);
if (!Number.isSafeInteger(parsedPort) || parsedPort < 1 || parsedPort > 65_535) {
  throw new Error("PPTX_UI_WEBSITE_PORT must be a valid TCP port.");
}

const viteOrigin = `http://${viteHost}:${parsedPort}`;
const studioStageOrigin = `${viteOrigin}/#editor`;
const studio = await startStudioServer({
  allowedOrigins: [viteOrigin, `http://localhost:${parsedPort}`],
});
console.log(`Studio stage: ${studioStageOrigin}`);

const packageManager = process.platform === "win32" ? "pnpm.cmd" : "pnpm";
const vite = spawn(packageManager, ["exec", "vite", "--host", viteHost, "--port", String(parsedPort), "--strictPort"], {
  cwd: new URL("..", import.meta.url),
  env: {
    ...process.env,
    PPTX_UI_STUDIO_URL: studio.url,
    PPTX_UI_STUDIO_TOKEN: studio.token,
    PPTX_UI_WEBSITE_ORIGIN: viteOrigin,
  },
  stdio: "inherit",
});

let closing: Promise<void> | undefined;
function close() {
  if (closing) return closing;
  closing = (async () => {
    if (vite.exitCode === null && !vite.killed) vite.kill("SIGTERM");
    await studio.close();
  })();
  return closing;
}

for (const signal of ["SIGINT", "SIGTERM"]) {
  process.once(signal, () => {
    void close().then(() => {
      process.exitCode = signal === "SIGINT" ? 130 : 143;
    });
  });
}

vite.once("error", (error) => {
  console.error(`Could not start Vite: ${error.message}`);
  void close().then(() => {
    process.exitCode = 1;
  });
});

vite.once("exit", (code, signal) => {
  void close().then(() => {
    process.exitCode = signal ? 1 : (code ?? 1);
  });
});
