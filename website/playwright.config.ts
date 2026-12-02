import { defineConfig } from "@playwright/test";

const compilerPort = 5187;
const unavailablePort = 5188;

export default defineConfig({
  testDir: "./e2e",
  fullyParallel: false,
  workers: 1,
  timeout: 90_000,
  expect: { timeout: 12_000 },
  reporter: "list",
  use: {
    baseURL: `http://127.0.0.1:${compilerPort}`,
    channel: "chrome",
    headless: true,
    screenshot: "only-on-failure",
    trace: "retain-on-failure",
  },
  webServer: [
    {
      command: `PPTX_UI_WEBSITE_PORT=${compilerPort} pnpm dev`,
      url: `http://127.0.0.1:${compilerPort}`,
      timeout: 120_000,
      reuseExistingServer: false,
    },
    {
      command: `pnpm dev:vite --mode standalone --host 127.0.0.1 --port ${unavailablePort} --strictPort`,
      url: `http://127.0.0.1:${unavailablePort}`,
      timeout: 60_000,
      reuseExistingServer: false,
    },
  ],
});
