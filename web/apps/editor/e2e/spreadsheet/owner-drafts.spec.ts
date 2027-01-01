import { randomUUID } from "node:crypto";
import { expect, test } from "@playwright/test";
import { sheetHeaders, sheetSession } from "../support/sheetIdentity.js";

test.skip(!process.env.SHEET_TEST_KEY, "需要两个已签名的测试账号");
test("同一浏览器转交所有权后，新账号不会接收或提交前任的离线编辑和未完成输入", async ({ browser, request, baseURL }) => {
  const recipient = "design-01";
  const owner = "dev-user";
  const root = new URL("./api/artifacts", baseURL!).href;
  const created = await request.post(root, { data: { kind: "spreadsheet", title: "离线转交-" + randomUUID() } });
  expect(created.status()).toBe(201);
  const { id } = await created.json();
  const api = root + "/" + id;
  const initial = sheetSession(owner);
  initial.storageState.origins[0].origin = new URL(baseURL!).origin;
  const context = await browser.newContext({ baseURL, ...initial });
  const pending = "尚未交付-" + randomUUID();
  const unfinished = "单元格输入-" + randomUUID();
  let current = owner;
  const transfer = async (next: string) => {
    const headers = sheetHeaders(current);
    const preview = await request.get(api + "/ownership?userId=" + next, { headers });
    expect(preview.ok(), await preview.text()).toBeTruthy();
    const plan = await preview.json();
    const result = await request.put(api + "/ownership", { data: plan, headers: {
      ...headers, "x-transaction-id": randomUUID(), "If-Match": '"' + plan.revision + '"',
    } });
    expect(result.status(), await result.text()).toBe(204);
    current = next;
    const login = await context.newPage();
    await login.goto("./api/health");
    await login.evaluate(({ name, value }) => localStorage.setItem(name, value), sheetSession(next).storageState.origins[0].localStorage[0]);
    await login.close();
  };
  const open = async () => {
    const page = await context.newPage();
    page.on("dialog", d => void d.accept());
    await page.goto("./?doc=" + id);
    await expect(page.locator('[data-cell="0:0"]')).toBeVisible();
    return page;
  };
  try {
    expect((await request.put(api + "/collaborators/" + recipient, { data: { role: "viewer" } })).status()).toBe(204);
    const original = await open();
    await context.setOffline(true);
    await original.locator('[data-cell="0:0"]').dblclick();
    const input = original.locator("input.ss-grid__editor");
    await input.fill(pending);
    await input.press("Enter");
    await expect(original.locator('[data-cell="0:0"]')).toHaveText(pending);
    await original.locator('[data-cell="0:1"]').dblclick();
    await input.fill(unfinished);
    await expect.poll(() => original.evaluate(() => JSON.stringify(localStorage))).toContain(unfinished);
    await original.close();
    await context.setOffline(false);
    await transfer(recipient);
    const writes: string[] = [];
    context.on("request", r => { if (r.url() === api + "/transactions") writes.push(r.postData() ?? ""); });
    const next = await open();
    await expect(next.locator('[data-cell="0:0"]')).toHaveText("");
    await expect(next.locator("input.ss-grid__editor")).toHaveCount(0);
    await expect(next.locator("body")).not.toContainText(unfinished);
    const read = async () => (await (await request.get(api + "/snapshot", { headers: sheetHeaders(current) })).json()).artifact;
    expect((await read()).revision).toBe(1);
    expect(writes).toEqual([]);
    await next.close();
    await transfer(owner);
    const back = await open();
    await expect(back.locator('[data-cell="0:0"]')).toHaveText(pending);
    await expect(back.locator("input.ss-grid__editor")).toHaveValue(unfinished);
    await expect.poll(async () => (await read()).revision).toBe(2);
    expect(writes).toHaveLength(1);
    expect(writes[0]).toContain(pending);
    expect(writes[0]).not.toContain(unfinished);
  } finally {
    await context.close();
    await request.delete(api, { headers: sheetHeaders(current) });
  }
});

test("从编辑器转交表格后，即使旧账号还在线也撤销原来的离线打开资格", async ({ page, request, baseURL }) => {
  const recipient = "design-02";
  const root = new URL("./api/artifacts", baseURL!).href;
  const created = await request.post(root, { data: { kind: "spreadsheet", title: "转交与离线副本" } });
  expect(created.status()).toBe(201);
  const { id } = await created.json();
  const api = root + "/" + id;
  const marker = () => page.evaluate(id => Boolean(localStorage.getItem("oo.offlineOwner." + id)), id);
  try {
    expect((await request.put(api + "/collaborators/" + recipient, { data: { role: "viewer" } })).status()).toBe(204);
    await page.goto("./?doc=" + id);
    await expect(page.locator('[data-cell="0:0"]')).toBeVisible();
    await expect.poll(marker).toBe(true);
    await page.getByRole("tab", { name: "协作", exact: true }).click();
    await page.getByRole("button", { name: "分享", exact: true }).click();
    await page.getByRole("button", { name: "转交所有权给 " + recipient }).click();
    const dialog = page.getByRole("dialog", { name: "转交所有权" });
    await dialog.getByRole("checkbox", { name: "我已核对接收人和权限变化" }).check();
    await dialog.getByRole("button", { name: "确认转交", exact: true }).click();
    await expect(page).toHaveURL(/shared=1/);
    await expect(page.locator('[data-cell="0:0"]')).toBeVisible();
    expect(await marker()).toBe(false);
    await page.context().setOffline(true);
    await expect(page.locator(".ss-grid")).toHaveCount(0);
  } finally {
    await page.context().setOffline(false);
    if ((await request.delete(api)).status() !== 204) await request.delete(api, { headers: sheetHeaders(recipient) });
  }
});

test("登录后查看的受保护附件不进入离线应用缓存，断网后不会返回旧正文", async ({ page, request, baseURL }) => {
  const root = new URL("./api/artifacts", baseURL!).href;
  const created = await request.post(root, { data: { kind: "document", title: "附件缓存验证" } });
  expect(created.status()).toBe(201);
  const { id } = await created.json();
  const api = root + "/" + id;
  const text = "仅在线读取-" + randomUUID();
  try {
    const response = await request.post(api + "/assets", { multipart: {
      file: { name: "内部记录.txt", mimeType: "text/plain", buffer: Buffer.from(text) },
    } });
    expect(response.status()).toBe(201);
    const url = api + "/assets/" + (await response.json()).assetId;
    await page.goto("./api/health");
    const legacy = baseURL!.endsWith("/office/") ? "open-office-gateway-shell-legacy" : "open-office-shell-legacy";
    const bundle = new URL("./assets/old.js", baseURL!).href;
    await page.evaluate(async ({ legacy, url, bundle }) => {
      const cache = await caches.open(legacy);
      await cache.put(url, new Response("旧版附件"));
      await cache.put(bundle, new Response("旧版模块"));
    }, { legacy, url, bundle });
    await page.goto("./?doc=" + id);
    await expect(page.locator("html")).toHaveAttribute("data-offline-shell", "ready", { timeout: 30000 });
    await expect.poll(() => page.evaluate(() => Boolean(navigator.serviceWorker.controller))).toBe(true);
    const read = () => page.evaluate(async url => {
      const response = await fetch(url).catch(() => null);
      return response ? { status: response.status, policy: response.headers.get("cache-control"), value: await response.text() } : null;
    }, url);
    expect(await read()).toEqual({ status: 200, policy: expect.stringContaining("no-store"), value: text });
    const entries = await page.evaluate(async () => {
      const keys = await caches.keys();
      return (await Promise.all(keys.map(async key => (await (await caches.open(key)).keys()).map(r => r.url)))).flat();
    });
    expect(entries).not.toContain(url);
    expect(entries).toContain(bundle);
    await page.context().setOffline(true);
    expect(await read()).toBeNull();
  } finally {
    await page.context().setOffline(false);
    await request.delete(api);
  }
});
