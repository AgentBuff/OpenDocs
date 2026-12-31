// Run with Node 24 on macOS after building oo-server and the editor.
// Use a private NSPasteboard, a throwaway signing key and local test storage.
import assert from "node:assert/strict";
import { execFileSync, spawn } from "node:child_process";
import { createHash, generateKeyPairSync, sign } from "node:crypto";
import { once } from "node:events";
import { mkdtemp, rm } from "node:fs/promises";
import { createServer } from "node:http";
import { tmpdir } from "node:os";
import { join, resolve } from "node:path";
import { test } from "node:test";
import { fileURLToPath } from "node:url";
import { chromium, expect } from "@playwright/test";
import { preview } from "vite";
import { localWps } from "../apps/editor/local-wps.plugin.ts";

const project = fileURLToPath(new URL("../../", import.meta.url));
const root = join(project, "web/apps/editor");
const outDir = resolve(process.env.OFFICE_DIST || join(root, "dist"));
const macOnly = process.platform !== "darwin" && "requires macOS and Swift";
async function listen(server) {
  server.listen(0, "127.0.0.1");
  await once(server, "listening");
  return "http://127.0.0.1:" + server.address().port;
}

test("editor config reserves the local route and builds the helper before a second permission check",
  { timeout: 60000, skip: macOnly }, async t => {
    const id = "12345678-0000-4000-8000-123456789abc";
    const requests = [];
    const api = createServer((req, res) => {
      requests.push(req.url);
      // Always deny the second check. Never execute the system clipboard reader.
      if (requests.length !== 1) return res.writeHead(403).end();
      res.end(JSON.stringify({ artifactId: id, role: "owner", kind: "document" }));
    });
    const env = { OO_API: process.env.OO_API, OO_WPS_PASTE: process.env.OO_WPS_PASTE };
    t.after(() => {
      api.close();
      for (const [key, value] of Object.entries(env)) {
        if (value === undefined) delete process.env[key];
        else process.env[key] = value;
      }
    });
    process.env.OO_API = await listen(api);
    for (const enabled of [false, true]) {
      process.env.OO_WPS_PASTE = enabled ? "1" : "0";
      const app = await preview({
        root, envDir: false, build: { outDir }, preview: { port: 0, host: "127.0.0.1" },
      });
      try {
        const origin = "http://127.0.0.1:" + app.httpServer.address().port;
        const result = await fetch(origin + "/api/local/wps-paste", {
          method: "POST", headers: {
            origin, "sec-fetch-site": "same-origin", authorization: "Bearer test",
            "x-office-paste-document": id, "x-office-paste-sha256": "a".repeat(64),
          },
        });
        assert.equal(result.status, enabled ? 403 : 404);
        assert.equal(await result.text(), "");
        assert.deepEqual(requests, Array(enabled ? 2 : 0).fill("/api/artifacts/" + id + "/access"));
      } finally { await app.close(); }
    }
  });

test("Core OIDC, Rust artifact permissions and WPS paste", { timeout: 120000, skip: macOnly }, async t => {
  const fixture = JSON.parse(execFileSync("swift", [
    "-D", "TEST", join(project, "scripts/wps-clipboard.swift"), "--emit-paste-fixture",
  ], { encoding: "utf8", timeout: 30000 }));
  const expectedDigest = createHash("sha256").update(fixture.html).digest("hex");
  const { privateKey, publicKey } = generateKeyPairSync("rsa", { modulusLength: 2048 });
  const jwk = { ...publicKey.export({ format: "jwk" }), kid: "test", use: "sig", alg: "RS256" };
  const members = new Map();
  let directoryStatus = 200;
  const issuer = createServer((req, res) => {
    if (req.url === "/api/v1/directory/me") {
      if (directoryStatus !== 200) return res.writeHead(directoryStatus).end();
      const data = members.get(req.headers.authorization);
      if (!data) return res.writeHead(401).end();
      return res.writeHead(200, { "content-type": "application/json" }).end(JSON.stringify({ code: 0, data }));
    }
    const caller = members.get(req.headers.authorization);
    if (caller && req.url === "/api/v1/tenants/" + caller.activeTenantId + "/members") {
      const data = [...members.values()].filter(m => m.activeTenantId === caller.activeTenantId)
        .map(m => ({ tenantId: m.activeTenantId, userId: m.userId, username: m.userId, status: 1 }));
      return res.writeHead(200, { "content-type": "application/json" }).end(JSON.stringify({ code: 0, data }));
    }
    if (req.url !== "/.well-known/jwks.json") return res.writeHead(404).end();
    res.writeHead(200, { "content-type": "application/json" }).end(JSON.stringify({ keys: [jwk] }));
  });
  const iss = await listen(issuer);
  const encode = obj => Buffer.from(JSON.stringify(obj)).toString("base64url");
  const token = (sub, tid) => {
    const head = encode({ alg: "RS256", kid: jwk.kid, typ: "JWT" });
    const body = encode({ iss, sub, tid, preferred_username: "tester", name: "测试用户",
      apps: ["office"], roles: [], exp: Math.floor(Date.now() / 1000) + 300 });
    const input = head + "." + body;
    const jwt = input + "." + sign("RSA-SHA256", Buffer.from(input), privateKey).toString("base64url");
    members.set("Bearer " + jwt, { userId: sub, activeTenantId: tid, enabledApps: ["office"] });
    return jwt;
  };
  const work = await mkdtemp(join(tmpdir(), "core-wps-"));
  const probe = createServer();
  const backend = await listen(probe);
  await new Promise(done => probe.close(done));
  const server = spawn(resolve(process.env.OO_SERVER_BIN || join(project, "target/debug/oo-server")), [], {
    env: { PATH: process.env.PATH, OO_BIND: new URL(backend).host, OO_DATA_DIR: work, CORE_ISSUER: iss },
    stdio: ["ignore", "ignore", "inherit"],
  });
  let app, browser;
  t.after(async () => {
    await browser?.close();
    if (app) await app.close();
    if (server.exitCode === null && !server.signalCode) {
      const exited = once(server, "exit");
      server.kill("SIGTERM");
      await exited;
    }
    issuer.close();
    await rm(work, { recursive: true, force: true });
  });
  await expect.poll(async () => {
    assert.equal(server.exitCode, null, "Test server exited");
    return fetch(backend + "/api/health").then(r => r.ok, () => false);
  }, { timeout: 15000 }).toBe(true);

  let reads = 0;
  let duringRead;
  const plugin = localWps(backend, async () => async digest => {
    reads++;
    await duringRead?.();
    return digest === expectedDigest ? Buffer.from(fixture.converted) : null;
  });
  app = await preview({
    configFile: false, envDir: false, root,
    plugins: [plugin], build: { outDir },
    preview: { port: 0, host: "127.0.0.1", proxy: { "/api": { target: backend, changeOrigin: true } } },
  });
  const origin = "http://127.0.0.1:" + app.httpServer.address().port;
  const owner = token("1001", "1");
  const headers = { authorization: "Bearer " + owner, "content-type": "application/json" };
  const create = async () => {
    const result = await fetch(backend + "/api/artifacts", {
      method: "POST", headers, body: JSON.stringify({ kind: "document", title: "WPS 图文" }),
    });
    assert.equal(result.status, 201);
    return (await result.json()).id;
  };
  const id = await create();
  await t.test("unavailable directory and disabled application cannot read a snapshot", async () => {
    const get = () => fetch(backend + "/api/artifacts/" + id + "/snapshot", { headers });
    const membership = members.get(headers.authorization);
    try {
      directoryStatus = 503;
      assert.equal((await get()).status, 503);
      directoryStatus = 200;
      membership.enabledApps = [];
      const denied = await get();
      assert.equal(denied.status, 403);
      assert.equal((await denied.json()).code, "core_access_revoked");
    } finally {
      directoryStatus = 200;
      membership.enabledApps = ["office"];
    }
    assert.equal((await get()).status, 200);
  });
  await t.test("another tenant and an unrelated account cannot read the clipboard", async () => {
    for (const other of [token("1001", "2"), token("1002", "1")]) {
      const denied = await fetch(origin + "/api/local/wps-paste", {
        method: "POST", headers: {
          origin, authorization: "Bearer " + other, "sec-fetch-site": "same-origin",
          "x-office-paste-document": id, "x-office-paste-sha256": expectedDigest,
        },
      });
      assert.equal(denied.status, 403);
      assert.equal(await denied.text(), "");
    }
    assert.equal(reads, 0);
  });

  await t.test("sharing directory and grants stay in the active Core tenant", async () => {
    token("2001", "2");
    const root = backend + "/api/artifacts/" + id;
    const directory = await fetch(root + "/organization", { headers });
    assert.equal(directory.status, 200);
    const { members } = await directory.json();
    assert.deepEqual(members.map(m => m.userId), ["1002"]);
    const invalid = await fetch(root + "/collaborators/2001", {
      method: "PUT", headers, body: JSON.stringify({ role: "editor" }),
    });
    assert.equal(invalid.status, 403);
  });

  await t.test("losing editor access while the helper runs withholds the converted HTML", async () => {
    const member = token("1003", "1");
    const url = backend + "/api/artifacts/" + id + "/collaborators/1003";
    const paste = () => fetch(origin + "/api/local/wps-paste", {
      method: "POST", headers: {
        origin, authorization: "Bearer " + member, "sec-fetch-site": "same-origin",
        "x-office-paste-document": id, "x-office-paste-sha256": expectedDigest,
      },
    });
    for (const role of ["viewer", "editor"]) {
      const grant = await fetch(url, { method: "PUT", headers, body: JSON.stringify({ role }) });
      assert.equal(grant.status, 204);
      if (role === "viewer") {
        assert.equal((await paste()).status, 403);
        assert.equal(reads, 0);
      }
    }
    let removed = false;
    duringRead = async () => {
      const result = await fetch(url, { method: "DELETE", headers });
      removed = result.status === 204;
    };
    try {
      const response = await paste();
      assert.equal(response.status, 403);
      assert.equal(await response.text(), "");
      assert.ok(removed);
      assert.equal(reads, 1);
    } finally { duringRead = undefined; }
  });

  browser = await chromium.launch();
  for (const menu of [false, true]) await t.test(menu ? "context menu" : "paste event", async () => {
    const doc = await create();
    const page = await browser.newPage({ serviceWorkers: "block", locale: "zh-CN" });
    const statuses = [];
    page.on("response", r => {
      if (r.url() === origin + "/api/local/wps-paste") statuses.push(r.status());
    });
    await page.addInitScript(accessToken => {
      localStorage.setItem("agentbuff.office.oidc.tokens.v1", JSON.stringify({ accessToken, tokenType: "Bearer", obtainedAt: Date.now() }));
    }, owner);
    const snapshot = async () => {
      const r = await fetch(backend + "/api/artifacts/" + doc + "/snapshot", { headers });
      assert.equal(r.status, 200);
      return (await r.json()).artifact;
    };
    try {
      await page.goto(origin + "/?doc=" + doc);
      const rows = page.locator(".block-row__content");
      await rows.first().click({ timeout: 15000 });
      await page.keyboard.type("abc");
      await page.keyboard.press("Enter");
      await page.keyboard.type("def");
      const saved = () => expect(page.locator(".editor__status")).toHaveText("所有更改已保存", { timeout: 12000 });
      await expect(rows).toHaveText(["abc", "def"]);
      await saved();
      const before = await snapshot();
      await rows.evaluateAll((els, { menu, html }) => {
        const text = el => document.createTreeWalker(el, NodeFilter.SHOW_TEXT).nextNode();
        getSelection().setBaseAndExtent(text(els[1]), 2, text(els[0]), 1);
        document.dispatchEvent(new Event("selectionchange"));
        if (!menu) {
          const data = new DataTransfer();
          data.setData("text/html", html);
          els[0].dispatchEvent(new ClipboardEvent("paste", { clipboardData: data, bubbles: true, cancelable: true }));
          return;
        }
        Object.defineProperty(navigator, "clipboard", {
          value: { read: async options => [new ClipboardItem({
            "text/plain": new Blob(["开头结尾"], { type: "text/plain" }),
            "text/html": new Blob([options?.unsanitized ? html : html.replace(" >", ">")], { type: "text/html" }),
          })] },
        });
        els[0].dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, cancelable: true, clientX: 240, clientY: 260 }));
      }, { menu, html: fixture.html });
      if (menu) await page.getByRole("menuitem", { name: "粘贴", exact: true }).click();
      await expect.poll(() => statuses).toEqual([200]);
      await expect(rows).toHaveText(["a", "开头", "结尾", "f"]);
      await saved();
      const pasted = await snapshot();
      assert.equal(pasted.revision, before.revision + 1);
      await page.keyboard.press("ControlOrMeta+z");
      await expect(rows).toHaveText(["abc", "def"]);
      await saved();
      assert.deepEqual((await snapshot()).payload, before.payload);
      await page.keyboard.press("ControlOrMeta+Shift+z");
      await expect(rows).toHaveText(["a", "开头", "结尾", "f"]);
      await saved();
      await page.reload();
      await expect(page.locator('.block-image img[alt="图"]').first()).toBeVisible();
      assert.deepEqual((await snapshot()).payload, pasted.payload);
    } finally { await page.close(); }
  });
  assert.equal(reads, 3);

  await t.test("another tab changing tenants unmounts the old document even for the same subject", async () => {
    const context = await browser.newContext({ serviceWorkers: "block" });
    try {
      const peer = await context.newPage();
      await peer.route(origin + "/test-login", route => route.fulfill({ contentType: "text/html", body: "<title>test</title>" }));
      await peer.goto(origin + "/test-login");
      const switchTo = accessToken => peer.evaluate(accessToken => {
        localStorage.setItem("agentbuff.office.oidc.tokens.v1", JSON.stringify({ accessToken, tokenType: "Bearer", obtainedAt: Date.now() }));
      }, accessToken);
      await switchTo(owner);
      const editor = await context.newPage();
      await editor.goto(origin + "/?doc=" + id);
      const rows = editor.locator(".block-row__content");
      await expect(rows.first()).toBeVisible({ timeout: 15000 });
      const verified = editor.waitForResponse(r => r.url() === origin + "/api/auth/me" && r.status() === 200, { timeout: 10000 });
      await switchTo(token("1001", "2"));
      assert.equal((await (await verified).json()).tenantId, "2");
      await expect(rows).toHaveCount(0);
      await expect(editor).toHaveURL(origin + "/");
      await expect(editor.getByText("WPS 图文", { exact: true })).toHaveCount(0);
      await peer.evaluate(() => localStorage.clear());
      await expect(editor.locator(".oo-auth-page")).toBeVisible();
      await expect(rows).toHaveCount(0);
    } finally { await context.close(); }
  });
});
