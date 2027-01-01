import { defineConfig } from "@playwright/test";
import { officeConfig } from "./playwright.base.js";

export default defineConfig({
  ...officeConfig(Number(process.env.OO_E2E_WEB_PORT ?? 15296)),
  testMatch: [/spreadsheet\/.*\.spec\.ts$/, /toolbar-workspace-(privacy|importrange)\.spec\.ts$/],
});
