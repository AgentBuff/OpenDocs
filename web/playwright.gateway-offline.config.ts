import { defineConfig } from "@playwright/test";
import { sheetOrigin, sheetSession } from "./apps/editor/e2e/support/sheetIdentity.js";
import sheets from "./playwright.sheets.config.js";

if (!Array.isArray(sheets.webServer)) throw new Error("Missing sheet test servers");
const [issuer, api, web] = sheets.webServer;
const port = Number(new URL(sheetOrigin).port);
const gateway = "http://127.0.0.1:15800";
const session = sheetSession("dev-user");
session.storageState.origins[0].origin = gateway;

export default defineConfig({
  ...sheets,
  testMatch: /spreadsheet\/(gateway-offline|offline-collaboration|owner-drafts|session-expiry|private-storage|point-and-extend|roster-pointing|locate)\.spec\.ts$/,
  use: { ...sheets.use, baseURL: gateway + "/office/", storageState: session.storageState },
  webServer: [
    issuer, api,
    { ...web, command: "pnpm --filter @open-office/editor exec vite build --config vite.sheets.config.ts --outDir node_modules/.vite-gateway-test --emptyOutDir && " +
      "OO_API=http://127.0.0.1:8788 pnpm --filter @open-office/editor exec vite preview --config vite.sheets.config.ts --outDir node_modules/.vite-gateway-test --host 127.0.0.1 --strictPort --port " + port },
    { command: "node ../../gateway/server.mjs", env: { AGENTBUFF_GATEWAY_HOST: "127.0.0.1", AGENTBUFF_GATEWAY_PORT: "15800",
        AGENTBUFF_OFFICE_WEB_PORT: String(port), AGENTBUFF_OFFICE_API_PORT: "8788" },
      url: gateway + "/office/", reuseExistingServer: false },
  ],
});
