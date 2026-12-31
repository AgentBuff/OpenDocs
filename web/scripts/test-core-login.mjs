// Runs a disposable Core H2 server and a new Office store. No external issuer,
// local browser profile, stored tokens or existing account are used.
import assert from "node:assert/strict";
import { spawn } from "node:child_process";
import { randomBytes } from "node:crypto";
import { once } from "node:events";
import { access, mkdtemp, rm } from "node:fs/promises";
import { createServer } from "node:net";
import { tmpdir } from "node:os";
import { join, resolve } from "node:path";
import { test } from "node:test";
import { setTimeout as delay } from "node:timers/promises";
import { fileURLToPath } from "node:url";
import { chromium, expect } from "@playwright/test";
import { preview } from "vite";

const project = fileURLToPath(new URL("../../", import.meta.url));
const host = "127.0.0.1";
const office = "http://127.0.0.1:5174"; // registered Core redirect URI
const jar = process.env.TEST_CORE_JAR;
const studio = "http://127.0.0.1:5175";
const studioJar = process.env.TEST_STUDIO_JAR;
const studioDist = process.env.TEST_STUDIO_DIST;
const server = resolve(process.env.OO_SERVER_BIN || join(project, "target/debug/oo-server"));
const outDir = resolve(process.env.OFFICE_DIST || join(project, "web/apps/editor/dist"));

async function freePort() {
  const probe = createServer().listen(0, host);
  await once(probe, "listening");
  const port = probe.address().port;
  await new Promise(done => probe.close(done));
  return port;
}

async function ready(child, endpoint, accept = () => true) {
  const end = Date.now() + 45000;
  while (Date.now() < end) {
    assert.equal(child.exitCode, null, "isolated service terminated before readiness");
    const res = await fetch(endpoint, { redirect: "error", signal: AbortSignal.timeout(1500) }).catch(() => null);
    if (res?.ok) {
      const info = await res.json();
      if (child.exitCode === null && accept(info)) return info;
    }
    await delay(150);
  }
  throw new Error("Isolated service readiness timed out");
}

async function stop(child) {
  if (!child?.pid || child.exitCode !== null || child.signalCode) return;
  const exited = once(child, "exit");
  child.kill("SIGTERM");
  const timeout = setTimeout(() => child.kill("SIGKILL"), 8000);
  try { await exited; } finally { clearTimeout(timeout); }
}

test("real Core H2 login, SSO, persistence and sign-out", { timeout: 140000 }, async t => {
  assert.ok(jar, "Set TEST_CORE_JAR to the freshly built Core test application");
  await Promise.all([resolve(jar), server, join(outDir, "index.html")].map(path => access(path)));
  const work = await mkdtemp(join(tmpdir(), "docs-core-login-"));
  const java = process.env.JAVA_HOME ? join(process.env.JAVA_HOME, "bin/java") : "java";
  let core, backend, app, browser;
  t.after(async () => {
    await browser?.close();
    await app?.close();
    await Promise.all([stop(backend), stop(core)]);
    await rm(work, { recursive: true, force: true });
  });

  const port = await freePort();
  const issuer = "http://" + host + ":" + port;
  const options = { cwd: work, stdio: "ignore", env: { PATH: process.env.PATH, CORE_ISSUER: issuer } };
  core = spawn(java, ["-jar", resolve(jar), "--spring.profiles.active=h2", "--server.address=" + host,
    "--management.endpoint.health.probes.enabled=true", "--management.endpoint.health.show-details=always",
    "--server.port=" + port, "--spring.datasource.url=jdbc:h2:mem:docs;MODE=PostgreSQL;DATABASE_TO_LOWER=TRUE;DEFAULT_NULL_ORDERING=HIGH;DB_CLOSE_DELAY=-1"],
    { ...options, env: { ...options.env, CORE_CREDENTIAL_KEY: randomBytes(32).toString("hex") } });
  // Discovery can respond while Core's ApplicationRunner is still registering
  // the Office client. Only authorize after Spring has accepted traffic.
  await ready(core, issuer + "/actuator/health", health => health.components?.readinessState?.status === "UP");
  const discovery = await ready(core, issuer + "/.well-known/openid-configuration");
  assert.equal(discovery.issuer, issuer);
  const api = "http://" + host + ":" + await freePort();
  backend = spawn(server, [], { ...options, env: { ...options.env, OO_BIND: new URL(api).host, OO_DATA_DIR: join(work, "docs") } });
  const config = await ready(backend, api + "/api/auth/config");
  assert.equal(config.issuer, issuer);
  assert.equal(config.clientId, "agentbuff-office");
  app = await preview({
    configFile: false, envDir: false, root: join(project, "web/apps/editor"), build: { outDir },
    preview: { port: 5174, strictPort: true, host, proxy: { "/api": { target: api, changeOrigin: true } } },
  });
  browser = await chromium.launch({ executablePath: process.env.CHROME_EXE });
  const context = await browser.newContext({ serviceWorkers: "block", locale: "zh-CN" });
  await context.route("**/*", route => {
    const url = new URL(route.request().url());
    const allowed = [office, issuer].includes(url.origin) || (studioJar && studioDist && url.origin === studio);
    return allowed ? route.continue() : route.abort();
  });
  const page = await context.newPage();
  page.setDefaultTimeout(10000);
  const login = p => p.getByTestId("sso-login-button");
  const menu = p => p.locator(".topbar-avatar-btn");
  const tokenKey = "agentbuff.office.oidc.tokens.v1";
  const events = [];
  context.on("response", res => {
    const { pathname } = new URL(res.url());
    if (["/login","/oauth2/authorize","/oauth2/token","/oauth/callback","/api/auth/me","/connect/logout"].includes(pathname))
      events.push([res.request().method(), pathname, res.status()]);
  });
  t.after(() => t.diagnostic(JSON.stringify(events)));

  await page.goto(office);
  await page.locator('input[name="username"]').waitFor();
  assert.equal(new URL(page.url()).origin, issuer);
  assert.equal(core.exitCode, null);
  // Only the public bootstrap fixture of the brand new in-memory H2 instance.
  await page.locator('input[name="username"]').fill("admin");
  await page.locator('input[name="password"]').fill("admin123");
  await page.locator("#loginForm button[type=submit]").click();
  await expect(menu(page)).toHaveCount(1, { timeout: 15000 });
  await expect(page).toHaveURL(office + "/");
  await expect(page).toHaveTitle("AgentBuff Office");
  await expect(page.getByText("Office", { exact: true }).first()).toBeVisible();
  assert.ok(events.some(([method, path, status]) => method === "POST" && path === "/oauth2/token" && status === 200));
  assert.ok(events.some(([, path, status]) => path === "/api/auth/me" && status === 200));

  if (studioJar || studioDist) {
    await t.test("Studio reuses the Office Core session for the same user", async t => {
      assert.ok(studioJar && studioDist, "Set both TEST_STUDIO_JAR and TEST_STUDIO_DIST");
      const port = await freePort();
      const api = "http://" + host + ":" + port;
      // The embedded editor still uses Studio's private gateway protocol.
      // Never direct synthetic writes to the standalone Office or a live gateway.
      const env = { PATH: process.env.PATH, STUDIO_CORE_ISSUER: issuer };
      let draftApi = "http://127.0.0.1:1";
      if (process.env.TEST_STUDIO_OFFICE_BIN) {
        draftApi = "http://" + host + ":" + await freePort();
        env.OO_STUDIO_SECRET = randomBytes(32).toString("hex");
        const draft = spawn(resolve(process.env.TEST_STUDIO_OFFICE_BIN), [], {
          ...options, env: { ...env, OO_BIND: new URL(draftApi).host, OO_DATA_DIR: join(work, "drafts") },
        });
        t.after(() => stop(draft));
        await ready(draft, draftApi + "/api/health");
        assert.equal((await fetch(draftApi + "/api/artifacts")).status, 401);
      }
      const service = spawn(java, ["-jar", resolve(studioJar), "--spring.profiles.active=h2",
        "--server.address=" + host, "--server.port=" + port, "--spring.h2.console.enabled=false",
        "--studio.office.url=" + draftApi,
        "--spring.datasource.url=jdbc:h2:mem:studio;MODE=PostgreSQL;DATABASE_TO_LOWER=TRUE;DEFAULT_NULL_ORDERING=HIGH;DB_CLOSE_DELAY=-1"],
        { ...options, env });
      let ui, tab;
      t.after(async () => {
        await tab?.close();
        await ui?.close();
        await stop(service);
      });
      await ready(service, api + "/api/auth/oidc/config", body => body.data?.issuer === issuer);
      ui = await preview({
        configFile: false, envDir: false, root: work, build: { outDir: resolve(studioDist) },
        preview: { port: 5175, strictPort: true, host, proxy: { "/api": { target: api, changeOrigin: true } } },
      });
      tab = await context.newPage();
      const [response] = await Promise.all([
        tab.waitForResponse(res => res.url() === studio + "/api/auth/oidc/exchange", { timeout: 15000 }),
        tab.goto(studio),
      ]);
      assert.equal(response.status(), 200);
      const result = await response.json();
      assert.equal(result.code, 0);
      const subject = token => JSON.parse(Buffer.from(token.split(".")[1], "base64url")).sub;
      const user = subject(result.data.accessToken);
      assert.ok(user);
      assert.equal(user, subject(await page.evaluate(key => JSON.parse(localStorage.getItem(key)).accessToken, tokenKey)));
      await expect(tab).toHaveURL(studio + "/superagent");
      if (process.env.TEST_STUDIO_OFFICE_BIN) {
        const created = await context.request.post(studio + "/api/data/office-sessions/generate", {
          headers: { Authorization: "Bearer " + result.data.accessToken },
          data: { name: "联调测试", text: "Studio Office smoke", format: "docx" },
        });
        assert.equal(created.status(), 200);
        const draft = await created.json();
        assert.equal(draft.code, 0);
        assert.ok(draft.data.artifactId && draft.data.materialId && draft.data.writable);
        assert.equal(draft.data.format, "docx");
      }
    });
  }

  const doc = await page.evaluate(async key => {
    const auth = JSON.parse(localStorage.getItem(key));
    const res = await fetch("/api/artifacts", {
      method: "POST", headers: { authorization: "Bearer " + auth.accessToken, "content-type": "application/json" },
      body: JSON.stringify({ kind: "document", title: "登录保存复验" }),
    });
    return { status: res.status, id: (await res.json()).id };
  }, tokenKey);
  assert.equal(doc.status, 201);
  assert.ok(doc.id);
  const url = office + "/?doc=" + doc.id;
  await page.goto(url);
  const rows = p => p.locator(".block-row__content");
  await rows(page).first().click();
  await page.keyboard.type("core-session-check");
  await expect(page.locator(".editor__status")).toHaveText("所有更改已保存", { timeout: 15000 });
  await page.reload();
  await expect(rows(page).first()).toHaveText("core-session-check");

  // Forget only the Office token. A fresh authorization code must restore the deep link.
  await page.evaluate(key => localStorage.removeItem(key), tokenKey);
  await page.reload();
  await expect(rows(page).first()).toHaveText("core-session-check", { timeout: 15000 });
  assert.equal(events.filter(([method, path, status]) => method === "POST" && path === "/oauth2/token" && status === 200).length, 2);

  // A switch in Core changes subsequent grants. Re-enter through the actual
  // authorization endpoint before checking the Office store with the new token.
  const changeTenant = async type => {
    const result = await page.evaluate(async ({ key, issuer, type }) => {
      const auth = JSON.parse(localStorage.getItem(key));
      const headers = { authorization: "Bearer " + auth.accessToken };
      const me = await fetch(issuer + "/api/v1/directory/me", { headers });
      if (!me.ok) return { status: me.status };
      const directory = (await me.json()).data;
      const target = directory.tenants.find(t => t.tenantType === type);
      if (!target) return { status: 0 };
      const changed = await fetch(issuer + "/api/v1/directory/me/switch-tenant", {
        method: "POST", headers, body: new URLSearchParams({ tenantId: String(target.id) }),
      });
      if (!changed.ok) return { status: changed.status };
      const active = (await changed.json()).data;
      localStorage.removeItem(key);
      return { status: changed.status, requested: String(target.id), active: String(active.activeTenantId) };
    }, { key: tokenKey, issuer, type });
    assert.equal(result.status, 200);
    assert.equal(result.active, result.requested);
    await page.goto(office);
    await expect(menu(page)).toBeVisible();
    const scope = await page.evaluate(async ({ key, id }) => {
      const headers = { authorization: "Bearer " + JSON.parse(localStorage.getItem(key)).accessToken };
      const identity = await (await fetch("/api/auth/me", { headers })).json();
      const listing = await (await fetch("/api/artifacts", { headers })).json();
      const snapshot = await fetch("/api/artifacts/" + id + "/snapshot", { headers });
      return { tenant: identity.tenantId, user: identity.userId, visible: listing.artifacts.some(a => a.id === id), status: snapshot.status };
    }, { key: tokenKey, id: doc.id });
    assert.equal(scope.tenant, result.requested);
    return scope;
  };
  const personal = await changeTenant("personal");
  assert.equal(personal.visible, false);
  assert.equal(personal.status, 403);
  const readTestToken = () => page.evaluate(key => JSON.parse(localStorage.getItem(key)).accessToken, tokenKey);
  const personalToken = await readTestToken();
  const enterprise = await changeTenant("enterprise");
  assert.notEqual(enterprise.tenant, personal.tenant);
  assert.equal(enterprise.user, personal.user);
  assert.equal(enterprise.visible, true);
  assert.equal(enterprise.status, 200);
  await page.goto(url);
  await expect(rows(page).first()).toHaveText("core-session-check");
  t.diagnostic("Core enterprise to personal to enterprise: same subject, isolated list and snapshot, saved content restored");
  if (process.env.TEST_PREVIOUS_SERVER || process.env.TEST_CORE_MIGRATOR) {
    const { rehearse } = await import("./core-upgrade-fixture.mjs");
    await t.test("offline tenant assignment, rejected mismatches and rollback to original store", async () => {
      await rehearse({ project, options, work, subject: enterprise.user, tenant: enterprise.tenant,
        enterpriseToken: await readTestToken(), personalToken, freePort, ready, stop, server, host });
    });
  }
  await t.test("disabled and departed H2 member loses access on the existing session", async () => {
    const { membership } = await import("./core-membership-fixture.mjs");
    await membership({ browser, issuer, office, api, ownerToken: await readTestToken(), tenant: enterprise.tenant,
      id: doc.id, tokenKey, menu });
  });
  const home = await context.newPage();
  await home.goto(office);
  await menu(home).click();
  await home.getByRole("button", { name: "退出登录", exact: true }).click();
  const authorizations = () => events.filter(([,path]) => path === "/oauth2/authorize").length;
  const previous = authorizations();
  await home.getByRole("button", { name: "退出统一登录", exact: true }).click();
  await expect(home).toHaveURL(office + "/login");
  await expect(login(home)).toBeVisible();
  await expect(home.locator("#oo-sso-title")).toHaveText("AgentBuff Office");
  await expect(login(page)).toBeVisible();
  await expect(rows(page)).toHaveCount(0);
  assert.equal(await home.evaluate(key => localStorage.getItem(key) === null, tokenKey), true);
  await page.reload();
  await expect(login(page)).toBeVisible();
  assert.equal(authorizations(), previous, "a peer started SSO during logout");
  assert.ok(events.some(([,path,status]) => path === "/connect/logout" && status === 302));
  await login(home).click();
  await expect(home.locator('input[name="password"]')).toBeVisible();
  assert.equal(new URL(home.url()).origin, issuer);
});
