import { randomUUID } from "node:crypto";
import { expect, test, type Page } from "@playwright/test";
import { sheetHeaders, sheetIssuer, sheetSession } from "../support/sheetIdentity.js";

test.skip(!process.env.SHEET_TEST_KEY, "需要临时签名的测试身份");

// Exercise the real client redirect, callback and /auth/me. Only the local
// issuer's interactive login and token exchange are stand-ins for Core.
async function prepareLogin(page: Page, base: string, user: string) {
  const code = randomUUID();
  const callback = new URL("./oauth/callback", base);
  let exchanges = 0;
  await page.route(sheetIssuer + "/oauth2/authorize?**", route => {
    const params = new URL(route.request().url()).searchParams;
    expect(params.get("redirect_uri")).toBe(callback.href);
    expect(params.get("state")).toBeTruthy();
    callback.searchParams.set("state", params.get("state")!);
    callback.searchParams.set("code", code);
    return route.fulfill({ status: 302, headers: { location: callback.href } });
  });
  await page.route(sheetIssuer + "/oauth2/token", async route => {
    const params = new URLSearchParams(route.request().postData()!);
    expect(params.get("code")).toBe(code);
    expect(params.get("code_verifier")).toBeTruthy();
    exchanges++;
    const token = JSON.parse(sheetSession(user).storageState.origins[0].localStorage[0].value).accessToken;
    await route.fulfill({ headers: { "access-control-allow-origin": new URL(base).origin },
      json: { access_token: token, token_type: "Bearer" } });
  });
  return () => exchanges;
}

for (const mode of ["保持页面", "刷新", "刷新且登录后目录过期"]) test(
  `所有者断网${mode}，登录到期后隐藏表格，恢复权限后只补交已确认的修改`, async ({ browser, request, baseURL }) => {
  const reload = mode !== "保持页面";
  const directoryExpired = mode === "刷新且登录后目录过期";
  const base = baseURL!;
  const root = new URL("./api/artifacts", base).href;
  const created = await request.post(root, { data: { kind: "spreadsheet", title: "到期恢复测试" } });
  expect(created.status()).toBe(201);
  const { id } = await created.json();
  const api = root + "/" + id;
  const session = sheetSession("dev-user", { exp: Math.floor(Date.now() / 1000) + 120 });
  session.storageState.origins[0].origin = new URL(base).origin;
  const context = await browser.newContext({ ...session, baseURL });
  const page = await context.newPage();
  page.on("dialog", d => void d.accept());
  const saved = "待同步-" + randomUUID();
  const draft = "仍在输入-" + randomUUID();
  const writes: string[] = [];
  const snapshot = async () => (await (await request.get(api + "/snapshot")).json()).artifact;
  try {
    await page.clock.install();
    const exchanges = await prepareLogin(page, base, "dev-user");
    await page.goto("./?doc=" + id);
    const a1 = page.locator('[data-cell="0:0"]');
    const input = page.locator("input.ss-grid__editor");
    await expect(a1).toBeVisible();
    await expect(page.locator("html")).toHaveAttribute("data-offline-shell", "ready");
    await context.setOffline(true);
    if (reload) {
      await page.reload();
      await expect(a1).toBeVisible();
    }
    await a1.dblclick();
    await input.fill(saved);
    await input.press("Enter");
    await expect(a1).toHaveText(saved);
    await page.locator('[data-cell="0:1"]').dblclick();
    await input.fill(draft);
    await page.clock.fastForward(150_000);
    await expect(a1).toHaveCount(0, { timeout: 3000 });
    const login = page.getByRole("button", { name: "重新登录", exact: true });
    await expect(login).toBeDisabled();
    await expect(page.locator("body")).toContainText("登录已过期");
    await expect(page.locator("body")).not.toContainText(saved);
    await expect(page.locator("input")).toHaveCount(0);
    if (reload) {
      await page.reload();
      await expect(login).toBeDisabled();
      await expect(a1).toHaveCount(0);
    }
    context.on("request", r => { if (r.url() === api + "/transactions") writes.push(r.postData() ?? ""); });
    await context.setOffline(false);
    await expect(login).toBeEnabled();
    expect(writes).toEqual([]);
    expect((await snapshot()).revision).toBe(1);
    const access = api + "/access";
    if (directoryExpired) {
      await page.route(access, route => route.fulfill({
        status: 503, json: { code: "directory_expired", error: "组织目录已过期" },
      }));
    }
    await login.click();
    if (directoryExpired) {
      const locked = page.getByRole("dialog", { name: "组织目录已过期" });
      await expect(locked).toBeVisible();
      await expect(a1).toHaveCount(0);
      await expect(input).toHaveCount(0);
      expect(writes).toEqual([]);
      expect((await snapshot()).revision).toBe(1);
      await page.unroute(access);
      await locked.getByRole("button", { name: "重新核对" }).click();
      await expect(locked).toHaveCount(0);
    }
    await expect(a1).toHaveText(saved);
    await expect(input).toHaveValue(draft);
    await expect.poll(async () => (await snapshot()).revision).toBe(2);
    expect(exchanges()).toBe(1);
    expect(writes).toHaveLength(1);
    expect(writes[0]).toContain(saved);
    expect(writes[0]).not.toContain(draft);
    expect(JSON.stringify((await snapshot()).payload)).not.toContain(draft);
  } finally {
    await context.close();
    await request.delete(api);
  }
});

for (const revoked of [false, true]) test(revoked
  ? "登录过期后转交文件并撤权，原账号重新登录不会显示或提交离线草稿"
  : "标签页休眠跨过登录期限，恢复后换成只读账号不会显示或提交原账号草稿", async ({ browser, request, baseURL }) => {
  const base = baseURL!;
  const root = new URL("./api/artifacts", base).href;
  const created = await request.post(root, { data: { kind: "spreadsheet", title: "切换账号测试" } });
  expect(created.status()).toBe(201);
  const { id } = await created.json();
  const api = root + "/" + id;
  const session = sheetSession("dev-user", { exp: Math.floor(Date.now() / 1000) + 120 });
  session.storageState.origins[0].origin = new URL(base).origin;
  const context = await browser.newContext({ ...session, baseURL });
  const page = await context.newPage();
  const draft = "原账号私有-" + randomUUID();
  const writes: string[] = [];
  const member = revoked ? "design-01" : "reader";
  let owner = "dev-user";
  try {
    expect((await request.put(api + "/collaborators/" + member, { data: { role: "viewer" } })).status()).toBe(204);
    const exchanges = await prepareLogin(page, base, revoked ? owner : member);
    await page.goto("./?doc=" + id);
    const a1 = page.locator('[data-cell="0:0"]');
    await expect(a1).toBeVisible();
    await context.setOffline(true);
    await a1.dblclick();
    await page.locator("input.ss-grid__editor").fill(draft);
    await page.locator("input.ss-grid__editor").press("Enter");
    await expect(a1).toHaveText(draft);
    context.on("request", r => { if (r.url() === api + "/transactions") writes.push(r.postData() ?? ""); });
    // Advance only wall time. A background tab's deadline timer has not run.
    await page.clock.setFixedTime(new Date(Date.now() + 180_000));
    await page.evaluate(() => window.dispatchEvent(new Event("pageshow")));
    await expect(page.getByRole("heading", { name: "登录已过期" })).toBeVisible();
    await expect(a1).toHaveCount(0);
    if (revoked) {
      const preview = await request.get(api + "/ownership?userId=" + member);
      expect(preview.ok(), await preview.text()).toBeTruthy();
      const plan = await preview.json();
      expect((await request.put(api + "/ownership", { data: plan, headers: {
        "x-transaction-id": randomUUID(), "If-Match": '"' + plan.revision + '"',
      } })).status()).toBe(204);
      owner = member;
      expect((await request.delete(api + "/collaborators/dev-user", { headers: sheetHeaders(owner) })).ok()).toBeTruthy();
    }
    await context.setOffline(false);
    const denied = revoked && page.waitForResponse(r => r.url().startsWith(api) && [403, 404].includes(r.status()));
    await page.getByRole("button", { name: "重新登录" }).click();
    if (denied) {
      await denied;
      await expect(page.locator(".viewer-error")).toContainText("返回文件列表");
      await expect(a1).toHaveCount(0);
    } else {
      await expect(page.getByRole("main", { name: "只读表格" })).toBeVisible();
      await expect(a1).toHaveText("");
    }
    expect(exchanges()).toBe(1);
    expect(writes).toEqual([]);
    await expect(page.locator("body")).not.toContainText(draft);
    const snapshot = await (await request.get(api + "/snapshot", { headers: sheetHeaders(owner) })).json();
    expect(snapshot.artifact.revision).toBe(1);
    expect(JSON.stringify(snapshot)).not.toContain(draft);
  } finally {
    await context.close();
    await request.delete(api, { headers: sheetHeaders(owner) });
  }
});
