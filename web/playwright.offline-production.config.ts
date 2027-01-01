import { defineConfig } from "@playwright/test";
import { officeConfig } from "./playwright.base.js";

// Run after pnpm build. Exercise hashed assets and the installed offline shell.
process.env.OO_COLLAB_DIST ??= "dist";
export default defineConfig({
  ...officeConfig(Number(process.env.OO_E2E_WEB_PORT ?? 5176)),
  testMatch: ["**/offline-collaboration.spec.ts", "**/offline-artifacts.spec.ts"],
  outputDir: "./test-results/offline-production",
});
