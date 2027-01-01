import { defineConfig } from "@playwright/test";
import { officeConfig } from "./playwright.base.js";

// Use a separate process and data directory from the ordinary policy suite.
export default defineConfig({
  ...officeConfig(undefined, true),
  testDir: "./apps/editor/integration",
  testMatch: "enforced-watermark.spec.ts",
  timeout: 240000,
  retries: 0,
});
