import { defineConfig, devices } from "@playwright/test";

import { createPublicKey, generateKeyPairSync } from "node:crypto";
import { sheetHeaders, sheetIssuer, sheetSession } from "./apps/editor/e2e/support/sheetIdentity.js";

const apiPort = 8788;
const webPort = Number(process.env.OO_E2E_WEB_PORT ?? 15175);
const apiOrigin = `http://127.0.0.1:${apiPort}`;
const webOrigin = `http://127.0.0.1:${webPort}`;

const base = defineConfig({
  testDir: "./apps/editor/e2e",
  outputDir: "./test-results",
  snapshotPathTemplate: "{testDir}/{testFilePath}-snapshots/{arg}{ext}",
  fullyParallel: false,
  forbidOnly: Boolean(process.env.CI),
  retries: process.env.CI ? 1 : 0,
  workers: 1,
  reporter: process.env.CI ? [["github"], ["html", { open: "never" }]] : [["list"], ["html", { open: "never" }]],
  use: {
    baseURL: webOrigin,
    trace: "retain-on-failure",
    screenshot: "only-on-failure",
    video: "retain-on-failure",
    viewport: { width: 1440, height: 960 },
    deviceScaleFactor: 1,
    colorScheme: "light",
    locale: "zh-CN",
  },
  expect: { timeout: 10_000 },
  webServer: [
    {
      command: "sh web/scripts/office-test-server.sh",
      gracefulShutdown: { signal: "SIGTERM", timeout: 10000 },
      cwd: "..",
      url: `${apiOrigin}/api/health`,
      timeout: 480_000,
      // Never mutate an unrelated service that already owns the test port.
      reuseExistingServer: false,
    },
    {
      // `pnpm run dev -- --port` is forwarded to the package script as a
      // literal `--` by the recursive runner in this workspace, so Vite keeps
      // its normal 5174 config port while Playwright waits for the test port. Invoke
      // the Vite binary directly to make the test server port deterministic.
      command: `OO_API=${apiOrigin} pnpm --filter @open-office/editor exec vite --host 127.0.0.1 --strictPort --port ${webPort}`,
      cwd: ".",
      url: webOrigin,
      timeout: 120_000,
      // A different Vite app on this port can return 200 for every editor URL.
      reuseExistingServer: false,
    },
  ],
  projects: [
    { name: "chromium", use: { ...devices["Desktop Chrome"] } },
  ],
});

export default base;

// Shared-writer tests launch their own issuer and APIs. Only standalone
// runs create a signing key, a local Core directory and a disposable store.
export function officeConfig(port = webPort, enforced = false) {
  process.env.OO_E2E_WEB_PORT = String(port);
  const sheetOrigin = "http://127.0.0.1:" + port;
  process.env.SHEET_TEST_KEY ??= generateKeyPairSync("rsa", { modulusLength: 2048 }).privateKey
    .export({ type: "pkcs8", format: "pem" }).toString();
  const jwk = { ...createPublicKey(process.env.SHEET_TEST_KEY).export({ format: "jwk" }), kid: "sheet-test", use: "sig", alg: "RS256" };
  if (!Array.isArray(base.webServer)) throw new Error("Missing editor test servers");
  const [api, editor] = base.webServer;
  const profile = process.env.OO_SHEET_PROFILE === "1";
  if (profile && (process.env.OO_E2E_ENCRYPTED !== "1" || !process.env.OO_COLLAB_DIST)) {
    throw new Error("协作计时需要 OO_E2E_ENCRYPTED=1 和预构建的 OO_COLLAB_DIST 目录");
  }
  const storage = process.env.OO_E2E_ENCRYPTED === "1" ? {
    command: "sh web/scripts/sheet-test-encrypted.sh",
  } : {};
  return defineConfig({
    ...base,
    use: { ...base.use, baseURL: sheetOrigin, ...sheetSession("dev-user", undefined, sheetOrigin), extraHTTPHeaders: sheetHeaders("dev-user") },
    webServer: [
      { command: "node scripts/sheet-test-issuer.mjs", url: sheetIssuer + "/.well-known/jwks.json",
        env: { CORE_ISSUER: sheetIssuer, SHEET_TEST_JWK: JSON.stringify(jwk) }, reuseExistingServer: false },
      { ...api, ...storage, env: { OO_ENFORCE_WATERMARK: enforced ? "1" : "0", CORE_ISSUER: sheetIssuer, CORE_JWKS_URI: sheetIssuer + "/.well-known/jwks.json" } },
      { ...editor, command: process.env.OO_COLLAB_DIST
        ? 'OO_API=http://127.0.0.1:8788 pnpm --filter @open-office/editor exec vite preview --config vite.sheets.config.ts --outDir "$OO_COLLAB_DIST" --host 127.0.0.1 --strictPort --port ' + new URL(sheetOrigin).port
        : editor.command.replace(/--port \d+$/, "--config vite.sheets.config.ts --port " + new URL(sheetOrigin).port), url: sheetOrigin },
    ],
  });
}
