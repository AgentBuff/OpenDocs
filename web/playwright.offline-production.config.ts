import { defineConfig } from "@playwright/test";
import base from "./playwright.config.js";

/** Run after pnpm build: exercise real hashed assets and the installed offline shell. */
export default defineConfig(base, {
  testMatch: ["**/offline-collaboration.spec.ts", "**/offline-artifacts.spec.ts"],
  outputDir: "./test-results/offline-production",
  use: { baseURL: "http://127.0.0.1:5176" },
  webServer: [
    ...(Array.isArray(base.webServer) ? [base.webServer[0]] : []),
    {
      command: "OO_API=http://127.0.0.1:8788 pnpm --filter @open-office/editor exec vite preview --host 127.0.0.1 --port 5176",
      cwd: ".",
      url: "http://127.0.0.1:5176",
      timeout: 60_000,
      reuseExistingServer: !process.env.CI,
    },
  ],
});
