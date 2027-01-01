import { expect, test } from "@playwright/test";
import { sheetSession } from "../support/sheetIdentity.js";
import { deleteFixture } from "../support/fixtures.js";

const base = "http://127.0.0.1:8788/api/artifacts";
let id: string;
test.beforeEach(async ({ request, baseURL }) => {
  test.skip(!baseURL?.endsWith("/office/"), "使用 playwright.gateway-offline.config.ts 运行");
  const response = await request.post(base, { data: { kind: "spreadsheet", title: "网关离线验证" } });
  expect(response.ok()).toBeTruthy();
  id = (await response.json()).id;
});
test.afterEach(async ({ request }) => {
  if (id) await deleteFixture(request, { artifactId: id, revision: 1 });
  id = "";
});

test("网关规范化入口，仅缓存 Office 静态资源，其他产品不受控制", async ({ page, baseURL }) => {
  await page.goto("/office?doc=" + id);
  await expect(page.locator("[data-cell='0:0']")).toBeVisible();
  await expect(page.locator("html")).toHaveAttribute("data-offline-shell", "ready", { timeout: 30000 });
  await expect(page).toHaveURL(baseURL + "?doc=" + id);
  await page.context().setOffline(true);
  await page.reload();
  await expect(page.locator("[data-cell='0:0']")).toBeVisible();
  const result = await page.evaluate(async () => {
    const scopes = (await navigator.serviceWorker.getRegistrations()).map(reg => reg.scope);
    const names = await caches.keys();
    const urls: string[] = [];
    for (const name of names) {
      const cache = await caches.open(name);
      for (const entry of await cache.keys()) {
        const response = await cache.match(entry);
        urls.push(entry.url, response!.url);
      }
    }
    return { scopes, names, urls, controlled: Boolean(navigator.serviceWorker.controller),
      studio: Boolean(await navigator.serviceWorker.getRegistration("/studio/")) };
  });
  expect(result.scopes).toEqual([baseURL]);
  expect(result.controlled).toBe(true);
  expect(result.studio).toBe(false);
  expect(result.names).toEqual([expect.stringMatching(/^open-office-gateway-shell-/)]);
  expect(result.urls).toContain(baseURL);
  expect(result.urls.some(url => url.endsWith(".wasm"))).toBe(true);
  expect(result.urls.filter(raw => {
    const url = new URL(raw);
    return url.origin !== new URL(baseURL!).origin || url.search || !/^\/office\/(?:assets\/[^/]+|fonts\/.+\.woff2?)?$/.test(url.pathname);
  })).toEqual([]);
});

test("共享填报人断网隐藏表格，撤权重连后不再恢复输入", async ({ browser, request, baseURL }) => {
  const user = "roster-worker-0";
  const collaborator = base + "/" + id + "/collaborators/" + user;
  expect((await request.put(collaborator, { data: { role: "editor" } })).status()).toBe(204);
  const auth = sheetSession(user);
  auth.storageState.origins[0].origin = new URL(baseURL!).origin;
  const page = await browser.newPage(auth);
  try {
    await page.goto("./?doc=" + id);
    await expect(page.locator("html")).toHaveAttribute("data-offline-shell", "ready", { timeout: 30000 });
    await page.locator("[data-cell='0:0']").dblclick();
    await page.locator(".ss-grid__editor").fill("成员私有草稿");
    await page.context().setOffline(true);
    await expect(page.locator(".ss-grid")).toHaveCount(0);
    await expect(page.getByText("网络已断开", { exact: false })).toBeVisible();
    const storage = await page.evaluate(id => ({ data: JSON.stringify(localStorage), owner: localStorage.getItem("oo.offlineOwner." + id) }), id);
    expect(storage.owner).toBeNull();
    expect(storage.data).not.toContain("成员私有草稿");
    expect((await request.delete(collaborator)).status()).toBe(204);
    const denied = page.waitForResponse(res => res.url().includes("/artifacts/" + id) && [403, 404].includes(res.status()));
    await page.context().setOffline(false);
    await denied;
    await expect(page.locator(".ss-grid")).toHaveCount(0);
    await expect(page.getByRole("button", { name: /继续填写/ })).toHaveCount(0);
    await expect(page.locator("body")).not.toContainText("成员私有草稿");
    const snapshot = await (await request.get(base + "/" + id + "/snapshot")).json();
    expect(snapshot.artifact.revision).toBe(1);
  } finally { await page.close(); }
});
