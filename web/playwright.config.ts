import { defineConfig, devices } from "@playwright/test";

export default defineConfig({
  testDir: "e2e",
  timeout: 90_000,
  fullyParallel: false,
  workers: 1,
  retries: 0,
  reporter: process.env.CI ? [["github"], ["html", { open: "never" }]] : "list",
  use: { baseURL: "http://localhost:5180", trace: "off", ...devices["Desktop Chrome"], viewport: { width: 1400, height: 900 } },
  webServer: { command: "node -e \"require('fs').rmSync('.cloudflare/state',{recursive:true,force:true})\" && npx cf dev --port 5180 --strictPort", url: "http://localhost:5180", reuseExistingServer: false, timeout: 120_000, gracefulShutdown: { signal: "SIGINT", timeout: 3000 } },
});
