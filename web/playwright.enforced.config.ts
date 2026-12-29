import { defineConfig } from "@playwright/test";
import normal from "./playwright.config";

// Run in its own process. Do not reuse an ordinary instance or weaken the
// normal file/space-policy suite by enabling enforcement globally there.
const servers = normal.webServer;
if (!Array.isArray(servers)) throw new Error("Expected separate server and editor");
export default defineConfig({
  ...normal,
  testDir: "./apps/editor/integration",
  testMatch: "enforced-watermark.spec.ts",
  timeout: 240000,
  retries: 0,
  webServer: servers.map((server,index) => index ? server : {
    ...server, command: "OO_TRUST_USER_HEADER=1 OO_ENFORCE_WATERMARK=1 " +
      server.command.replaceAll(".e2e-data",".e2e-data/enforced"),
  }),
});
