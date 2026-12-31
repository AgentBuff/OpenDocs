import { expect, test, type Page } from "@playwright/test";
import { sheetHeaders, sheetSession } from "../support/sheetIdentity.js";
import { readArtifactRevision } from "../support/fixtures.js";

const api = "http://127.0.0.1:8788/api/artifacts";
const cell = (page: Page, key: string) => page.locator('[data-cell="' + key + '"]');
const list = (page: Page) => page.getByRole("button", { name: "在线协作者" });
const marker = (page: Page, address: string) => page.locator('[data-peer-range="' + address + '"]');
let id: string;
test.beforeEach(async ({ request }) => {
  const res = await request.post(api, { data: { kind: "spreadsheet", title: "跨账号在线选区" } });
  expect(res.ok()).toBeTruthy();
  id = (await res.json()).id;
  for (const [user, role] of [["writer", "editor"], ["reader", "viewer"]]) {
    expect((await request.put(api + "/" + id + "/collaborators/" + user, { data: { role } })).status()).toBe(204);
  }
});
test.afterEach(async ({ request }) => { await request.delete(api + "/" + id); });

test("双账号跨表定位，编辑时只发位置，提交后实时更新，退出后移除选区", async ({ page, request, browser }) => {
  const peer = await browser.newPage(sheetSession("writer"));
  const url = "/?doc=" + id;
  const revision = () => readArtifactRevision(request, id);
  const sent: string[] = [];
  peer.on("request", req => { if (req.method() === "PUT" && req.url().includes("/presence/")) sent.push(req.postData() ?? ""); });
  try {
    await page.goto(url);
    await page.getByTitle("新建工作表").click();
    await expect.poll(revision).toBe(2);
    await page.locator(".ss__sheet-tab").first().click();
    await peer.goto(url);
    await peer.locator(".ss__sheet-tab").last().click();
    await cell(peer, "1:1").dragTo(cell(peer, "3:2"));
    await expect(list(page)).toContainText("2 人在线");
    await list(page).click();
    const row = page.getByRole("region", { name: "在线协作者" }).getByRole("button", { name: /writer/ });
    await expect(row).toContainText("Sheet 2!B2:C4");
    await expect(marker(page, "B2:C4")).toHaveCount(0);
    await row.click();
    await expect(page.locator(".ss__sheet-tab.is-active")).toContainText("Sheet 2");
    await expect(cell(page, "3:2")).toHaveClass(/is-selected/);
    await expect(marker(page, "B2:C4")).toBeVisible();
    await cell(peer, "2:2").dblclick();
    const input = peer.locator(".ss-grid__editor");
    await input.fill("未提交内容9876");
    await expect(marker(page, "C3")).toHaveClass(/is-editing/);
    expect(sent.length).toBeGreaterThan(0);
    expect(sent.join("")).not.toContain("未提交内容9876");
    const presence = await (await request.get(api + "/" + id + "/presence")).text();
    expect(presence).not.toContain("未提交内容9876");
    await expect(cell(page, "2:2")).toHaveText("");
    expect(await revision()).toBe(2);
    await input.press("Enter");
    await expect(cell(page, "2:2")).toHaveText("未提交内容9876", { timeout: 12000 });
    await expect(marker(page, "C3").filter({ hasText: "编辑中" })).toHaveCount(0);
    await expect(list(page)).toBeVisible();
    expect(await revision()).toBe(3);
    await peer.getByRole("button", { name: "所有文件", exact: true }).click();
    await expect(list(page)).toHaveCount(0);
    expect(await revision()).toBe(3);
  } finally { await peer.close(); }
});

test("只读成员可定位，开启隐私填写后不再收到其他成员身份与位置，撤权后离开", async ({ page, request, browser }) => {
  const reader = await browser.newPage(sheetSession("reader"));
  const writer = await browser.newPage(sheetSession("writer"));
  const path = api + "/" + id;
  try {
    await Promise.all([page, reader, writer].map(p => p.goto("/?doc=" + id + "&shared=1")));
    await cell(writer, "3:2").click();
    await cell(reader, "1:1").click();
    await expect(list(page)).toContainText("3 人在线");
    await expect(marker(page, "B2")).toHaveText("reader");
    await expect(marker(reader, "C4")).toHaveText("writer");
    await list(reader).click();
    await reader.getByRole("region", { name: "在线协作者" }).getByRole("button", { name: /writer/ }).click();
    await expect(cell(reader, "3:2")).toHaveClass(/is-active/);
    await cell(reader, "3:2").dblclick();
    await expect(reader.locator(".ss-grid__editor")).toHaveCount(0);
    const policy = path + "/spreadsheet-protections";
    expect((await request.patch(policy, { data: { expectedVersion: 0, expectedRevision: 1,
      sheetId: "sheet-1", enabled: true, column: 0, wholeRow: true } })).status()).toBe(200);
    await expect(list(reader)).toHaveCount(0);
    await expect(list(writer)).toHaveCount(0);
    await expect(reader.locator(".ss-peer-range")).toHaveCount(0);
    await expect(reader.getByText("整行隐私 · 仅本人填写行可见")).toBeVisible();
    await cell(writer, "5:4").click();
    await expect(marker(page, "E6")).toHaveText("writer");
    const pageData = await request.get(path + "/presence", { headers: sheetHeaders("reader") });
    expect(pageData.status()).toBe(200);
    const people = (await pageData.json()).participants;
    expect(people.every((member: { actorId: string }) => member.actorId === "reader")).toBe(true);
    await expect(reader.locator(".ss-peer-range")).toHaveCount(0);
    expect((await request.delete(path + "/collaborators/writer")).status()).toBe(204);
    await expect(marker(page, "E6")).toHaveCount(0);
    expect((await request.get(path + "/presence", { headers: sheetHeaders("writer") })).status()).toBe(403);
    expect(await readArtifactRevision(request, id)).toBe(1);
  } finally { await reader.close(); await writer.close(); }
});

test("双击到第一次输入之间收到远端修改，离开不回写旧值，冲突可采用或继续", async ({ page, request, browser }) => {
  const peer = await browser.newPage(sheetSession("writer"));
  const editor = page.locator(".ss-grid__editor");
  const conflict = page.getByRole("alert", { name: "单元格输入冲突" });
  const revision = () => readArtifactRevision(request, id);
  async function remote(value: string, expected: number) {
    await cell(peer, "2:2").dblclick();
    await peer.locator(".ss-grid__editor").fill(value);
    await peer.locator(".ss-grid__editor").press("Enter");
    await expect(page.locator(".ss__status-meta").last()).toHaveText("revision " + expected, { timeout: 12000 });
  }
  try {
    await Promise.all([page, peer].map(p => p.goto("/?doc=" + id)));
    await cell(page, "2:2").dblclick();
    await expect(editor).toBeFocused();
    await remote("同事的第一版", 2);
    await editor.press("Enter");
    await expect(editor).toHaveCount(0);
    await expect(cell(page, "2:2")).toHaveText("同事的第一版");
    expect(await revision()).toBe(2);
    for (const n of [3, 4]) {
      await cell(page, "2:2").dblclick();
      await expect(editor).toBeFocused();
      await remote("同事的版本" + n, n);
      await editor.fill("我的输入" + n);
      await expect(conflict).toContainText("同事的版本" + n);
      await expect(conflict).toContainText("我的输入" + n);
      await editor.press("Enter");
      await expect(conflict).toBeVisible();
      expect(await revision()).toBe(n);
      if (n === 3) {
        await conflict.getByText("采用当前单元格").click();
        await expect(cell(page, "2:2")).toHaveText("同事的版本3");
        await expect(editor).toHaveCount(0);
      } else {
        await conflict.getByText("保留输入并继续").click();
        await expect(editor).toBeFocused();
        await page.keyboard.press("Enter");
        await expect(cell(peer, "2:2")).toHaveText("我的输入4", { timeout: 12000 });
        expect(await revision()).toBe(5);
      }
      await expect(conflict).toHaveCount(0);
    }
  } finally { await peer.close(); }
});

test("两人基于同一版本编辑不同格，先后到达的提交都可见", async ({ page, request, browser }) => {
  const peer = await browser.newPage(sheetSession("writer"));
  let release!: () => void;
  const hold = new Promise<void>(resolve => { release = resolve; });
  try {
    await Promise.all([page, peer].map(p => p.goto("/?doc=" + id)));
    await cell(page, "1:1").dblclick();
    await page.locator(".ss-grid__editor").fill("左");
    await cell(peer, "1:2").dblclick();
    await peer.locator(".ss-grid__editor").fill("右");
    const tx = "**/artifacts/" + id + "/transactions";
    await peer.route(tx, async route => { await hold; await route.continue(); }, { times: 1 });
    const pending = peer.waitForRequest(tx, { timeout: 8000 });
    await peer.locator(".ss-grid__editor").press("Enter");
    await pending;
    await page.locator(".ss-grid__editor").press("Enter");
    await expect.poll(() => readArtifactRevision(request, id)).toBe(2);
    release();
    await expect.poll(() => readArtifactRevision(request, id), { timeout: 10000 }).toBe(3);
    for (const p of [page, peer]) {
      await expect(cell(p, "1:1")).toHaveText("左");
      await expect(cell(p, "1:2")).toHaveText("右");
    }
  } finally { release(); await peer.close(); }
});

test("共享成员新建工作表时延迟响应，不能误写旧表，完成后只编辑新表", async ({ browser, request }) => {
  const peer = await browser.newPage(sheetSession("writer"));
  let resume!: () => void;
  const held = new Promise<void>(resolve => { resume = resolve; });
  try {
    await peer.goto("/?doc=" + id);
    await cell(peer, "0:0").click();
    const path = "**/artifacts/" + id + "/transactions";
    await peer.route(path, async route => { await held; await route.continue(); }, { times: 1 });
    const pending = peer.waitForRequest(path);
    await peer.getByTitle("新建工作表").click();
    await pending;
    const surface = peer.locator("main.ss");
    await expect(surface).toHaveAttribute("aria-busy", "true");
    const box = (await cell(peer, "0:0").boundingBox())!;
    await peer.mouse.dblclick(box.x + 10, box.y + 10);
    await peer.keyboard.type("123");
    await expect(peer.locator(".ss-grid__editor")).toHaveCount(0);
    expect(await readArtifactRevision(request, id)).toBe(1);
    resume();
    await expect(surface).toHaveAttribute("aria-busy", "false");
    await expect(peer.locator(".ss__sheet-tab.is-active")).toContainText("Sheet 2");
    await cell(peer, "0:0").dblclick();
    await peer.locator(".ss-grid__editor").fill("新表内容");
    await peer.locator(".ss-grid__editor").press("Enter");
    await expect.poll(() => readArtifactRevision(request, id)).toBe(3);
    const snapshot = await (await request.get(api + "/" + id + "/snapshot")).json();
    const [original, created] = snapshot.artifact.payload.data.sheets;
    expect(original.cells).toHaveLength(0);
    expect(created.cells[0].value).toBe("新表内容");
  } finally { resume(); await peer.close(); }
});
