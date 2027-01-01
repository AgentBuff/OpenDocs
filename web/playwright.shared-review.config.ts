// Started by scripts/test-shared-review.mjs with two isolated, encrypted APIs.
// The editor and Studio must reach different processes for the same request.
import { defineConfig } from "@playwright/test";
import { sheetOrigin, sheetSession, sheetHeaders } from "./apps/editor/e2e/support/sheetIdentity.js";
import base from "./playwright.base.js";

const primary = Number(process.env.OO_TEST_PRIMARY);
const peer = Number(process.env.OO_REVIEW_PEER_PORT);
if (!process.env.SHEET_TEST_KEY || !process.env.OO_COLLAB_DIST || !process.env.OO_STUDIO_TEST_DIST ||
    !Number.isInteger(peer) || peer < 1 || peer > 65535 || primary === peer ||
    !Number.isInteger(primary) || primary < 1 || primary > 65535) throw new Error("需要双实例 Studio 测试服务");
export default defineConfig({
  ...base,
  retries: 0,
  testMatch: /spreadsheet\/office-(context|text-permissions)\.spec\.ts$/,
  use: {
    ...base.use, baseURL: sheetOrigin, ...sheetSession("dev-user"), extraHTTPHeaders: sheetHeaders("dev-user"),
    actionTimeout: 13000, trace: "off", video: "off",
  },
  webServer: {
    command: "OO_API=http://127.0.0.1:" + primary + " pnpm --filter @open-office/editor exec vite preview " +
      '--config vite.sheets.config.ts --outDir "$OO_COLLAB_DIST" --host 127.0.0.1 --strictPort --port ' +
      new URL(sheetOrigin).port,
    url: sheetOrigin,
    reuseExistingServer: false,
  },
});
