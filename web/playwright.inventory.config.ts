import { defineConfig } from "@playwright/test";
import signedEditor from "./playwright.sheets.config.js";

// The workspace and notification inventory needs a distinct owner and member.
export default defineConfig({
  ...signedEditor,
  testMatch: /toolbar-inventory\.spec\.ts$/,
});
