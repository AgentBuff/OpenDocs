// Started by scripts/test-shared-writers.mjs after both temporary APIs and
// their shared identity fixture are ready. Each origin has a distinct proxy.
import { defineConfig } from "@playwright/test";
import { sheetOrigin, sheetSession, sheetHeaders } from "./apps/editor/e2e/support/sheetIdentity.js";
import base from "./playwright.base.js";

const ports = [Number(process.env.OO_TEST_PRIMARY), Number(process.env.OO_TEST_PEER)];
if (!process.env.SHEET_TEST_KEY || !process.env.OO_COLLAB_DIST || ports[0] === ports[1] ||
    !ports.every(p=>Number.isInteger(p) && p > 0 && p <= 65535)) throw new Error("需要双实例隔离测试服务");
const first = Number(new URL(sheetOrigin).port);
export default defineConfig({
  ...base,
  retries: 0,
  testMatch: /spreadsheet\/shared-delivery\.spec\.ts$/,
  use: {...base.use,baseURL:sheetOrigin,...sheetSession("dev-user"),extraHTTPHeaders:sheetHeaders("dev-user"),
    trace:"off",video:"off"},
  webServer: ports.map((port,i)=>({
    // Both previews serve the same read-only dist. Each still requires its own free port.
    command: "OO_API=http://127.0.0.1:"+port+" pnpm --filter @open-office/editor exec vite preview --bypass-lock "+
      '--config vite.sheets.config.ts --outDir "$OO_COLLAB_DIST" --host 127.0.0.1 --strictPort --port '+(first+i),
    url:"http://127.0.0.1:"+(first+i),
    reuseExistingServer:false,
  })),
});
