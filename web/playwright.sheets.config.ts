import { defineConfig } from "@playwright/test";
import { createPublicKey, generateKeyPairSync } from "node:crypto";
import { sheetHeaders, sheetIssuer, sheetOrigin, sheetSession } from "./apps/editor/e2e/support/sheetIdentity.js";
import base from "./playwright.config.js";

process.env.SHEET_TEST_KEY ??= generateKeyPairSync("rsa", { modulusLength: 2048 }).privateKey
  .export({ type: "pkcs8", format: "pem" }).toString();
const jwk = { ...createPublicKey(process.env.SHEET_TEST_KEY).export({ format: "jwk" }), kid: "sheet-test", use: "sig", alg: "RS256" };
if (!Array.isArray(base.webServer)) throw new Error("Missing editor test servers");
const [api, editor] = base.webServer;
const storage = process.env.OO_E2E_ENCRYPTED === "1" ? {
  command: "sh web/scripts/sheet-test-encrypted.sh",
  gracefulShutdown: { signal: "SIGTERM" as const, timeout: 10000 },
} : {};
export default defineConfig({
  ...base,
  testMatch: [/spreadsheet\/.*\.spec\.ts$/, /toolbar-workspace-(privacy|importrange)\.spec\.ts$/],
  use: { ...base.use, baseURL: sheetOrigin, ...sheetSession("dev-user"), extraHTTPHeaders: sheetHeaders("dev-user") },
  webServer: [
    { command: "node scripts/sheet-test-issuer.mjs", url: sheetIssuer + "/.well-known/jwks.json",
      env: { CORE_ISSUER: sheetIssuer, SHEET_TEST_JWK: JSON.stringify(jwk) }, reuseExistingServer: false },
    { ...api, ...storage, env: { CORE_ISSUER: sheetIssuer, CORE_JWKS_URI: sheetIssuer + "/.well-known/jwks.json" } },
    { ...editor, command: editor.command.replace(/--port \d+$/, "--config vite.sheets.config.ts --port " + new URL(sheetOrigin).port), url: sheetOrigin },
  ],
});
