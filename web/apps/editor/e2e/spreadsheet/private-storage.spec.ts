import { expect, test, type Page } from "@playwright/test";
import { randomUUID } from "node:crypto";
import { sheetHeaders } from "../support/sheetIdentity.js";

test.skip(!process.env.SHEET_TEST_KEY, "需要临时签名身份");
const storage = (page: Page) => page.evaluate(() => JSON.stringify([localStorage, sessionStorage]));
const marker = (page: Page, id: string) => page.evaluate(id => localStorage.getItem("oo.offlineOwner." + id), id);

for (const mode of ["整行隐私", "在线切换隐私列", "缺少离线许可"]) test(mode + "下所有者的快照和未提交输入不写入浏览器存储",
  async ({ page, request, baseURL }) => {
  const root = new URL("./api/artifacts", baseURL).href;
  const created = await request.post(root, { data: { kind: "spreadsheet", title: "企业收集存储验证" } });
  expect(created.status()).toBe(201);
  const { id } = await created.json();
  const api = root + "/" + id;
  const saved = "填报内容-" + randomUUID(), draft = "未提交-" + randomUUID();
  const snap = api + "/snapshot";
  const cell = page.locator('[data-cell="1:0"]');
  const input = page.locator("input.ss-grid__editor");
  const protect = async () => {
    const updated = await request.patch(api + "/spreadsheet-protections", { data: {
      expectedRevision: 2, expectedVersion: 0, sheetId: "sheet-1", column: 0,
      enabled: true, ...(mode === "整行隐私" && { wholeRow: true, publicHeader: true }),
    } });
    expect(updated.status(), await updated.text()).toBe(200);
  };
  try {
    const transactionId = randomUUID();
    const write = await request.post(api + "/transactions", {
      headers: { "If-Match": '"1"', "x-transaction-id": transactionId },
      data: { protocolVersion: 1, transactionId, intentId: randomUUID(), artifactId: id,
        actorId: "test", origin: "local", baseRevision: 1, commands: [{
          typeId: "spreadsheet.setCell", commandId: randomUUID(),
          payload: { type: "setCell", sheetId: "sheet-1", row: 1, column: 0, value: saved },
        }] },
    });
    expect(write.status()).toBe(200);
    if (mode === "整行隐私") await protect();
    if (mode === "缺少离线许可") await page.route(snap, async route => {
      const response = await route.fetch();
      const headers = response.headers();
      delete headers["x-office-offline-copy"];
      await route.fulfill({ response, headers });
    });
    // Also catch a transient write that a later cleanup could hide.
    await page.addInitScript(needles => {
      const write = Storage.prototype.setItem;
      Storage.prototype.setItem = function (key, value) {
        if (needles.some(text => String(value).includes(text))) {
          document.documentElement.dataset.sensitiveWrite = "yes";
        }
        write.call(this, key, value);
      };
    }, mode === "在线切换隐私列" ? [draft] : [saved, draft]);
    await page.goto("./?doc=" + id);
    await expect(cell).toHaveText(saved);
    await expect(page.locator("html")).toHaveAttribute("data-offline-shell", "ready");
    if (mode === "在线切换隐私列") {
      await expect.poll(() => storage(page)).toContain(saved);
      await expect.poll(() => marker(page, id)).toBeTruthy();
      await protect();
      await page.evaluate(() => window.dispatchEvent(new Event("focus")));
    }
    await expect.poll(async () => (await storage(page)).includes(saved), {timeout: 3500}).toBe(false);
    expect(await marker(page, id)).toBeNull();
    await cell.dblclick();
    await input.fill(draft);
    expect((await storage(page)).includes(draft)).toBe(false);
    await input.press("Enter");
    await expect.poll(async () => JSON.stringify(await (await request.get(snap)).json())).toContain(draft);
    await expect(cell).toHaveText(draft);
    expect((await storage(page)).includes(draft)).toBe(false);
    expect(await marker(page, id)).toBeNull();
    if (mode !== "缺少离线许可") {
      expect((await request.get(snap)).headers()["x-office-offline-copy"]).toBe("deny");
    }
    await expect(page.locator("html")).not.toHaveAttribute("data-sensitive-write", "yes");
    await page.context().setOffline(true);
    await page.reload();
    await expect(page.getByRole("heading", { name: "此文件需要联网打开" })).toBeVisible();
    await expect(cell).toHaveCount(0);
    expect((await storage(page)).includes(draft)).toBe(false);
    await page.context().setOffline(false);
    await expect(cell).toHaveText(draft);
    await expect(page.getByText("不保存离线副本", { exact: true })).toBeVisible();
    await expect(page.locator("html")).not.toHaveAttribute("data-sensitive-write", "yes");
    expect((await storage(page)).includes(draft)).toBe(false);
  } finally {
    await page.context().setOffline(false);
    await request.delete(api);
  }
});

test("只有普通工作簿的所有者可收到离线许可", async ({ request, baseURL }) => {
  const root = new URL("./api/artifacts", baseURL).href;
  const { id } = await (await request.post(root, { data: { kind: "spreadsheet", title: "离线许可" } })).json();
  const api = root + "/" + id;
  try {
    expect((await request.put(api + "/collaborators/reader", { data: { role: "viewer" } })).ok()).toBeTruthy();
    for (const user of ["dev-user", "reader"]) {
      const response = await request.get(api + "/snapshot", { headers: sheetHeaders(user) });
      expect(response.ok()).toBeTruthy();
      expect(response.headers()["x-office-offline-copy"]).toBe(user === "dev-user" ? "owner" : "deny");
    }
  } finally { await request.delete(api); }
});

test("收集表未配置额外的整行隐私时，所有者仍不会缓存答卷", async ({ request, page, baseURL }) => {
  const root = new URL("./api/artifacts", baseURL).href;
  const { id } = await (await request.post(root, { data: { kind: "spreadsheet", title: "收集表存储验证" } })).json();
  const api = root + "/" + id;
  const answer = "合成答卷-" + randomUUID();
  try {
    const result = await request.put(api + "/collection", {
      headers: { "x-transaction-id": randomUUID(), "if-match": '"1"' },
      data: { type: "save", version: 0, access: { published: true, allowed: ["writer"], once: true, deadline: null },
        form: { title: "问卷", description: "合成数据", closing: "收到",
          questions: [{ title: "备注", kind: "text", required: true, options: [], min: 0, max: 1 }] } },
    });
    expect(result.status(), await result.text()).toBe(200);
    const { current } = await result.json();
    const submitted = await request.post(root + "/collections/" + current.id, {
      headers: { ...sheetHeaders("writer"), "x-transaction-id": randomUUID(), "if-match": '"1"' },
      data: { answers: [[answer]] },
    });
    expect(submitted.status(), await submitted.text()).toBe(204);
    expect((await request.get(api + "/snapshot")).headers()["x-office-offline-copy"]).toBe("deny");
    await page.goto("./?doc=" + id);
    await page.getByText("收集结果", { exact: true }).click();
    await expect(page.locator('[data-cell="1:2"]')).toHaveText(answer);
    expect((await storage(page)).includes(answer)).toBe(false);
    expect(await marker(page, id)).toBeNull();
  } finally { await request.delete(api); }
});

test("隐私开启前的本机操作完成同步后清理旧副本，断网新增内容只在页面中等待同步", async ({ page, request, baseURL }) => {
  const root = new URL("./api/artifacts", baseURL).href;
  const { id } = await (await request.post(root, { data: { kind: "spreadsheet", title: "隐私切换" } })).json();
  const api = root + "/" + id;
  const before = "原有操作-" + randomUUID(), after = "仅页面暂存-" + randomUUID();
  const context = page.context();
  const first = page.locator('[data-cell="1:0"]'), second = page.locator('[data-cell="2:0"]');
  const input = page.locator("input.ss-grid__editor");
  const snapshot = async () => (await (await request.get(api + "/snapshot")).json()).artifact;
  try {
    await page.goto("./?doc=" + id);
    await expect(first).toBeVisible();
    await context.setOffline(true);
    await first.dblclick();
    await input.fill(before);
    await input.press("Enter");
    await expect(first).toHaveText(before);
    expect((await storage(page)).includes(before)).toBe(true);
    const policy = await request.patch(api + "/spreadsheet-protections", { data: {
      sheetId: "sheet-1", expectedVersion: 0, expectedRevision: 1, enabled: true, column: 0, wholeRow: true,
    } });
    expect(policy.status()).toBe(200);
    await context.setOffline(false);
    await expect.poll(async () => (await snapshot()).revision).toBe(2);
    await expect(page.getByText("不保存离线副本", { exact: true })).toBeVisible();
    await expect.poll(async () => (await storage(page)).includes(before)).toBe(false);
    expect(JSON.stringify(await snapshot())).toContain(before);
    await context.setOffline(true);
    await second.dblclick();
    await input.fill(after);
    await input.press("Enter");
    await expect(second).toHaveText(after);
    const panel = page.getByLabel("离线同步");
    await expect(panel).toContainText("仅保留在此页面");
    await expect(panel).not.toContainText("已保存在本机");
    await expect(panel.getByRole("button", { name: "下载本地草稿" })).toHaveCount(0);
    expect((await storage(page)).includes(after)).toBe(false);
    expect((await snapshot()).revision).toBe(2);
    const confirm = page.waitForEvent("dialog", { timeout: 3000 });
    const leave = page.getByRole("button", { name: "所有文件", exact: true }).click();
    const warning = await confirm;
    await warning.dismiss();
    await leave;
    expect(warning.message()).toContain("未同步的更改");
    await expect(second).toHaveText(after);
    await context.setOffline(false);
    await expect.poll(async () => (await snapshot()).revision).toBe(3);
    await expect(panel).toHaveCount(0);
    expect(JSON.stringify(await snapshot())).toContain(after);
    expect((await storage(page)).includes(after)).toBe(false);
  } finally { await context.setOffline(false); await request.delete(api); }
});

test("同账号另一标签页未能读取区域保护变更时也停止持久化，解除后重新打开才恢复", async ({ page, request, baseURL }) => {
  const root = new URL("./api/artifacts", baseURL).href;
  const { id } = await (await request.post(root, { data: { kind: "spreadsheet", title: "区域保护同步" } })).json();
  const api = root + "/" + id;
  const peer = await page.context().newPage();
  const draft = "临时内容-" + randomUUID();
  const rules = [{ sheetId: "sheet-1", range: { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 },
    defaultAccess: "hidden", members: {} }];
  const policy = api + "/spreadsheet-protections";
  const label = (tab: Page) => tab.getByText("不保存离线副本", { exact: true });
  const cell = peer.locator('[data-cell="0:0"]');
  try {
    await peer.route(policy, route => route.abort("internetdisconnected"));
    for (const tab of [page, peer]) {
      await tab.goto("./?doc=" + id);
      await expect(tab.locator('[data-cell="0:0"]')).toBeVisible();
      await expect.poll(() => marker(tab, id)).toBeTruthy();
    }
    expect((await request.put(policy, { data: { expectedVersion: 0, expectedRevision: 1, rules } })).status()).toBe(200);
    await page.evaluate(() => window.dispatchEvent(new Event("focus")));
    await expect(label(page)).toBeVisible();
    await expect(label(peer)).toBeVisible();
    expect((await request.get(api + "/snapshot")).headers()["x-office-offline-copy"]).toBe("deny");
    expect(await marker(peer, id)).toBeNull();
    await cell.dblclick();
    await peer.locator(".ss-grid__editor").fill(draft);
    expect((await storage(peer)).includes(draft)).toBe(false);
    await peer.locator(".ss-grid__editor").press("Escape");
    expect((await request.put(policy, { data: { expectedVersion: 1, expectedRevision: 1, rules: [] } })).status()).toBe(200);
    await page.evaluate(() => window.dispatchEvent(new Event("focus")));
    await expect(label(page)).toBeVisible();
    await page.reload();
    await expect(page.locator('[data-cell="0:0"]')).toBeVisible();
    await expect.poll(() => marker(page, id)).toBeTruthy();
    await expect(label(page)).toHaveCount(0);
    await expect(label(peer)).toBeVisible();
  } finally { await peer.close(); await request.delete(api); }
});
