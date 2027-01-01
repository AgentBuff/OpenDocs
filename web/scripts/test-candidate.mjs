// Run the packaged browser and server together, without rebuilding either one.
import { spawnSync } from "node:child_process";
import { createHash } from "node:crypto";
import { mkdtempSync, readFileSync, writeFileSync } from "node:fs";
import { createRequire } from "node:module";
import { tmpdir } from "node:os";
import { join, resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { checkResults } from "./p1-results.mjs";

const [name, mode = "full", ...extra] = process.argv.slice(2);
if (!/^docs-v(?:33|34|35)-p1-\d\d$/.test(name) || !["full", "list", "watermark"].includes(mode) || extra.length)
  throw new Error("用法 node scripts/test-candidate.mjs docs-v35-p1-NN [list|full|watermark]");

const web = fileURLToPath(new URL("../", import.meta.url));
const root = resolve(web, "..");
const bundle = join(root, ".dev-data", name);
const output = mkdtempSync(join(tmpdir(), "docs-candidate-"));
const enforced = mode === "watermark";
const cli = createRequire(import.meta.url).resolve("@playwright/test/cli");
const reports = file => join(output, file);
const json = file => JSON.parse(readFileSync(reports(file), "utf8"));
console.log("回归目录", output);

function verify() {
  const manifest = readFileSync(join(bundle, "SHA256SUMS"), "utf8");
  const files = new Set();
  for (const line of manifest.trimEnd().split("\n")) {
    const match = /^[a-f0-9]{64}  (.+)$/.exec(line);
    const file = match?.[1];
    if (!file || file.split("/").some(part => !part || part === "." || part === "..") || files.has(file))
      throw new Error("无效的候选包文件清单");
    files.add(file);
  }
  for (const file of ["oo-server", "dist/index.html", "BUILD.txt"]) {
    if (!files.has(file)) throw new Error("清单缺少 " + file);
  }
  const check = spawnSync("shasum", ["-a", "256", "-c", "SHA256SUMS"], {
    cwd: bundle, stdio: ["ignore", "ignore", "inherit"],
  });
  if (check.status !== 0) throw check.error ?? new Error("候选包文件校验失败");
  return createHash("sha256").update(manifest).digest("hex");
}

const digest = verify();
console.log(name, digest);
writeFileSync(reports("bundle.txt"), name + "\n" + digest + "\n" + readFileSync(join(bundle, "BUILD.txt"), "utf8"));
const api = "http://127.0.0.1:" + (enforced ? 15896 : 8788);
const port = enforced ? 15986 : 15979;
const baseURL = "http://127.0.0.1:" + port;
const config = {
  testDir: join(web, "apps/editor", enforced ? "integration" : "e2e"),
  ...(enforced && { testMatch: "enforced-watermark.spec.ts" }),
  outputDir: reports("artifacts"),
  snapshotPathTemplate: "{testDir}/{testFilePath}-snapshots/{arg}{ext}",
  updateSnapshots: "none", forbidOnly: true, retries: 0,
  fullyParallel: !enforced, workers: enforced ? 1 : 4,
  timeout: 240000, expect: { timeout: 15000 }, projects: [{ name: "chromium" }],
  use: {
    actionTimeout: 10000, browserName: "chromium", baseURL,
    viewport: { width: 1280, height: 720 }, locale: "zh-CN", colorScheme: "light",
    screenshot: "only-on-failure",
  },
  webServer: [
    {
      command: '"$OO_TEST_BIN"', cwd: root, url: api + "/api/health", reuseExistingServer: false,
      env: {
        OO_TEST_BIN: join(bundle, "oo-server"), OO_BIND: new URL(api).host,
        OO_DATA_DIR: reports("data"), OO_DIRECTORY_FILE: "web/apps/editor/e2e/support/directory.json",
        ...(enforced && { OO_ENFORCE_WATERMARK: "1" }),
      },
    },
    {
      command: 'pnpm --filter @open-office/editor exec vite preview --bypass-lock --outDir "$OO_TEST_DIST" --host 127.0.0.1 --strictPort --port ' + port,
      cwd: web, url: baseURL + "/", reuseExistingServer: false,
      env: { OO_API: api, OO_TEST_DIST: join(bundle, "dist") },
    },
  ],
};
const path = reports("playwright.config.cjs");
writeFileSync(path, "module.exports = " + JSON.stringify(config, null, 2));
function run(plan) {
  const args = plan ? ["--list", "--reporter=json"] : ["--reporter=list,json"];
  const env = Object.fromEntries(Object.entries(process.env).filter(([key]) => !/^(OO_|VITE_|PLAYWRIGHT_JSON_|DATABASE_URL$)/.test(key)));
  const result = spawnSync(process.execPath, [cli, "test", "-c", path, ...args], {
    cwd: web, stdio: ["ignore", plan ? "ignore" : "inherit", "inherit"],
    env: { ...env, SHEET_TEST_KEY: "", OO_LEGACY_CANDIDATE: "1", OO_TRUST_USER_HEADER: "1", PLAYWRIGHT_JSON_OUTPUT_FILE: reports(plan ? "plan.json" : "run.json") },
  });
  if (result.error) throw result.error;
  if (result.signal || (plan && result.status !== 0)) throw new Error("Playwright 运行失败，请检查回归目录");
  return result.status;
}
run(true);
const plan = json("plan.json");
if (plan.errors?.length || !plan.suites.length) throw new Error("测试清单为空或收集失败");
console.log("测试文件", plan.suites.length);
if (mode !== "list") {
  let status;
  try {
    status = run(false);
  } finally {
    if (verify() !== digest) throw new Error("测试中途更换了候选包");
  }
  // Playwright also exits nonzero for ordinary test failures. Compare those
  // reports with the frozen plan so a failure cannot hide missing tests.
  const summary = checkResults(plan, [json("run.json")]);
  if (status !== 0) throw new Error("Playwright 运行失败，请检查回归目录");
  writeFileSync(reports("checked.json"), JSON.stringify(summary, null, 2));
  console.log("首次执行通过", summary.passed);
}
