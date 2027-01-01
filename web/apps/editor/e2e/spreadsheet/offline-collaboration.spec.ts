import { sheetSession } from "../support/sheetIdentity.js";
import { expect, test, type APIRequestContext, type Page } from "@playwright/test";
import type { SnapshotEnvelope } from "@open-office/schema/artifact";
import { verifyOfflinePanel, downloadDraft } from "../support/offlineDraft.js";
import { deleteFixture } from "../support/fixtures.js";

const base = "http://127.0.0.1:8788/api/artifacts";
async function snapshot(request: APIRequestContext, id: string): Promise<SnapshotEnvelope> {
  const response = await request.get(`${base}/${id}/snapshot`); expect(response.ok()).toBeTruthy(); return response.json();
}
function cells(s: SnapshotEnvelope) { if (s.artifact.payload.kind !== "spreadsheet") throw new Error("wrong artifact"); return s.artifact.payload.data.sheets[0].cells; }
async function editRemote(request: APIRequestContext, id: string, column: number, value: string, row = 0) {
  const s = await snapshot(request, id); if (s.artifact.payload.kind !== "spreadsheet") throw new Error("wrong artifact");
  const transactionId = crypto.randomUUID();
  const response = await request.post(`${base}/${id}/transactions`, {
    headers: { "if-match": `"${s.artifact.revision}"`, "x-transaction-id": transactionId },
    data: { protocolVersion: 1, artifactId: id, baseRevision: s.artifact.revision, transactionId, intentId: crypto.randomUUID(), actorId: "remote-editor", origin: "local", commands: [{ commandId: crypto.randomUUID(), typeId: "spreadsheet.setCell", payload: { type: "setCell", sheetId: s.artifact.payload.data.sheets[0].id, row, column, value, formula: null, attrs: {} } }] },
  }); expect(response.ok(), await response.text()).toBeTruthy();
}
async function open(page: Page, id: string) {
  page.on("dialog", dialog => void dialog.accept());
  await page.goto(`./?doc=${id}`); await expect(page.locator("[data-cell='0:0']")).toBeVisible();
  await expect(page.locator("html")).toHaveAttribute("data-offline-shell", "ready");
}
async function enter(page: Page, text: string, column = 0) {
  await page.locator(`[data-cell='0:${column}']`).dblclick();
  const editor = page.locator("input.ss-grid__editor"); await editor.fill(text); await editor.press("Enter");
  await expect(page.locator(`[data-cell='0:${column}']`)).toHaveText(text.startsWith("=") ? "7" : text);
}
const secondRow = (page: Page) => page.locator('[data-cell="1:0"],[data-cell="1:1"],[data-cell="1:2"],[data-cell="1:3"]');

async function shiftStores(page: Page) {
  await secondRow(page).first().click();
  await secondRow(page).nth(1).click({ modifiers: ["Shift"] });
  await page.getByRole("tab", { name: "插入", exact: true }).click();
  await page.getByRole("button", { name: "行列", exact: true }).click();
  await page.getByRole("menuitem", { name: "插入单元格，现有单元格右移" }).click();
  await expect(secondRow(page)).toHaveText(["", "", "南山店", "福田店"]);
}

test.describe("Spreadsheet canonical offline collaboration", () => {
  let id: string;
  test.beforeEach(async ({ request }) => { const response = await request.post(base, { data: { kind: "spreadsheet", title: "E2E offline spreadsheet" } }); expect(response.ok()).toBeTruthy(); id = (await response.json()).id; });
  test.afterEach(async ({ request }) => { await deleteFixture(request, { artifactId: id, revision: 1 }); });

  test("opens cached cells offline, restores after reload and closed-tab reopen, then syncs once", async ({ page, context, request }) => {
    await open(page, id); await context.setOffline(true); await page.reload();
    await expect(page.locator("[data-cell='0:0']")).toBeVisible();
    await enter(page, "local value"); await enter(page, "=SUM(3,4)", 1);
    await page.reload(); await expect(page.locator("[data-cell='0:0']")).toHaveText("local value"); await expect(page.locator("[data-cell='0:1']")).toHaveText("7");
    await page.close(); const reopened = await context.newPage(); await reopened.goto(`./?doc=${id}`);
    await expect(reopened.locator("[data-cell='0:0']")).toHaveText("local value");
    const copy = await verifyOfflinePanel(reopened, id, "spreadsheet", "local value", 3);
    expect(JSON.stringify(copy.payload.data)).toContain("=SUM(3,4)");
    expect((await snapshot(request, id)).artifact.revision).toBe(1);
    await context.setOffline(false);
    // Two offline edits are replayed independently. The first acknowledgement
    // alone does not mean the formula has reached the server.
    await expect.poll(async () => (await snapshot(request, id)).artifact.revision).toBe(3);
    await expect(reopened.locator("[aria-label=离线同步]")).toHaveCount(0);
    const synced = await snapshot(request, id);
    expect(synced.artifact.revision).toBe(3);
    expect(cells(synced).find(cell => cell.column === 0)?.value).toBe("local value");
    expect(cells(synced).find(cell => cell.column === 1)?.formula).toBe("=SUM(3,4)");
  });

  test("浏览器存储已满并且保存断线时提示保留窗口，可备份内存中的更改并重试", async ({ page, request }, info) => {
    await open(page, id);
    await page.evaluate(() => {
      const set = Storage.prototype.setItem;
      Storage.prototype.setItem = function (key, value) {
        if (key.startsWith("open-office:offline-artifact:")) throw new DOMException("Storage full", "QuotaExceededError");
        set.call(this, key, value);
      };
    });
    let connected = false;
    const transactions = new Set<string>();
    await page.route("**/transactions", route => {
      transactions.add(route.request().postDataJSON().transactionId);
      return connected ? route.continue() : route.abort("internetdisconnected");
    });
    await enter(page, "临时销售记录");
    const panel = page.getByLabel("离线同步");
    await expect(panel).toContainText("当前离线");
    await expect(panel).toContainText("请保持页面打开");
    await expect(panel).not.toContainText("已保存在本机");
    await expect(panel.getByRole("button", { name: "收起同步提示" })).toHaveCount(0);
    await downloadDraft(page, id, "spreadsheet", "临时销售记录");
    await info.attach("offline-storage-full.png", { body: await page.screenshot({ animations: "disabled" }), contentType: "image/png" });
    expect((await snapshot(request, id)).artifact.revision).toBe(1);
    connected = true;
    await panel.getByRole("button", { name: "重试同步" }).click();
    await expect.poll(async () => (await snapshot(request, id)).artifact.revision).toBe(2);
    expect(cells(await snapshot(request, id))[0].value).toBe("临时销售记录");
    expect(transactions.size).toBe(1);
    await expect(panel.getByRole("button", { name: "下载本地草稿" })).toHaveCount(0);
  });

  for (const kind of ["grid", "formula"] as const) test(`restores an unfinished ${kind} draft without committing it during offline refresh`, async ({ page, context, request }) => {
    await open(page, id); await context.setOffline(true);
    const target = page.locator("[data-cell='1:2']"); await target.click(); if (kind === "grid") await target.dblclick();
    const editor = kind === "grid" ? page.locator("input.ss-grid__editor") : page.getByRole("textbox", { name: "公式栏" });
    await editor.fill("unfinished local input"); await page.reload();
    await expect(editor).toHaveValue("unfinished local input"); expect(cells(await snapshot(request, id))).toHaveLength(0);
    await editor.press("Enter"); await context.setOffline(false);
    await expect.poll(async () => cells(await snapshot(request, id)).find(cell => cell.row === 1 && cell.column === 2)?.value).toBe("unfinished local input");
  });

  test("rebases distinct cells and preserves both editors' values", async ({ page, context, request }) => {
    await open(page, id); await context.setOffline(true); await enter(page, "local A1");
    await editRemote(request, id, 1, "remote B1"); await context.setOffline(false);
    await expect.poll(async () => cells(await snapshot(request, id)).sort((a, b) => a.column - b.column).map(cell => cell.value)).toEqual(["local A1", "remote B1"]);
    await expect(page.locator("[data-cell='0:1']")).toHaveText("remote B1");
  });

  for (const choice of ["local", "remote"] as const) test(`retains both overlapping versions until the ${choice} choice and keeps unrelated edits`, async ({ page, context, request }) => {
    await open(page, id); await context.setOffline(true); await enter(page, "local A1"); await enter(page, "local B1", 1);
    await editRemote(request, id, 0, "remote A1"); await context.setOffline(false);
    const panel = page.locator("[aria-label=离线同步]"); await expect(panel).toContainText("发现同时编辑");
    const copy = await downloadDraft(page, id, "spreadsheet", "local A1");
    expect(JSON.stringify(copy.payload.data)).not.toContain("remote A1");
    await panel.getByText("比较本机和远端内容").click(); await expect(panel).toContainText("local A1"); await expect(panel).toContainText("remote A1");
    await panel.getByRole("button", { name: choice === "local" ? "保留我的修改" : "采用远端修改" }).click();
    await expect.poll(async () => cells(await snapshot(request, id)).find(cell => cell.column === 0)?.value).toBe(choice === "local" ? "local A1" : "remote A1");
    await expect.poll(async () => cells(await snapshot(request, id)).find(cell => cell.column === 1)?.value).toBe("local B1");
  });

  test("reviews each cell after reload, rejects a stale choice and commits only retained edits", async ({ page, context, request }, testInfo) => {
    await open(page, id);
    const original = await snapshot(request, id);
    if (original.artifact.payload.kind !== "spreadsheet") throw new Error("wrong artifact");
    const sheet = original.artifact.payload.data.sheets[0].name;
    await context.setOffline(true);
    await enter(page, "第一版");
    await enter(page, "=SUM(3,4)", 1);
    await enter(page, "已确认", 2);
    await enter(page, "第二版");
    await page.reload();
    await expect(page.locator("[data-cell='0:0']")).toHaveText("第二版");
    const status = page.locator(".ss__status");
    await expect(status).toHaveText("离线 · 4 项待同步");
    await editRemote(request, id, 0, "客户报价");
    await editRemote(request, id, 1, "待复核");
    await context.setOffline(false);
    const panel = page.getByLabel("离线同步");
    await panel.getByText("比较本机和远端内容").click();
    const a = panel.getByRole("group", { name: sheet + " · A1" });
    const b = panel.getByRole("group", { name: sheet + " · B1" });
    await expect(status).toHaveText("待处理保存冲突");
    await expect(a).toContainText("第二版");
    await expect(a).not.toContainText("第一版");
    await expect(a).toContainText("客户报价");
    await expect(b).toContainText("=SUM(3,4)");
    const apply = panel.getByRole("button", { name: "应用所选版本" });
    const remote = a.getByRole("radio", { name: "远端修改" });
    const local = b.getByRole("radio", { name: "我的修改" });
    await remote.check();
    await expect(apply).toBeDisabled();
    await panel.getByRole("button", { name: "清空选择" }).click();
    await expect(remote).not.toBeChecked();
    await remote.check(); await local.check();
    await editRemote(request, id, 0, "客户最终报价");
    const newer = await snapshot(request, id);
    await apply.click();
    await expect(panel).toContainText("远端内容再次更新");
    await expect(a).toContainText("客户最终报价");
    await expect(remote).not.toBeChecked(); await expect(local).not.toBeChecked();
    expect((await snapshot(request, id)).artifact).toEqual(newer.artifact);
    await remote.check(); await local.check();
    await testInfo.attach("逐格比较与选择", { body: await panel.screenshot(), contentType: "image/png" });
    await apply.click();
    await expect(panel).toHaveCount(0);
    await expect(page.locator("[data-cell='0:0']")).toHaveText("客户最终报价");
    await expect(page.locator("[data-cell='0:1']")).toHaveText("7");
    // Closing the conflict panel accepts the decision. Only an ACK confirms the last edit.
    await expect(status).toHaveText(`已同步 · revision ${newer.artifact.revision + 2}`);
    const final = await snapshot(request, id);
    expect(final.artifact.revision).toBe(newer.artifact.revision + 2);
    expect(cells(final).find(cell => cell.column === 0)?.value).toBe("客户最终报价");
    expect(cells(final).find(cell => cell.column === 1)?.formula).toBe("=SUM(3,4)");
    expect(cells(final).find(cell => cell.column === 2)?.value).toBe("已确认");
    await page.reload();
    await expect(page.locator("[data-cell='0:2']")).toHaveText("已确认");
    expect((await snapshot(request, id)).artifact.revision).toBe(final.artifact.revision);
  });

  for (const keepLocal of [false, true]) test(`resolves an offline link batch as one operation (${keepLocal ? "local" : "remote"}) and retains other cells`, async ({ page, context, request }) => {
    await editRemote(request, id, 0, "目录");
    await editRemote(request, id, 1, "旧标题");
    await open(page, id);
    await context.setOffline(true);
    await page.locator("[data-cell='0:0']").click();
    await page.locator("[data-cell='0:1']").click({ modifiers: ["Shift"] });
    await page.keyboard.press("Control+k");
    const dialog = page.getByRole("dialog", { name: "批量插入链接" });
    const href = "https://example.org/guide";
    await dialog.getByLabel("链接地址").fill(href);
    await dialog.getByRole("button", { name: "插入", exact: true }).click();
    const links = page.locator(".ss-grid__viewport a[href='https://example.org/guide']");
    await expect(links).toHaveCount(2);
    await expect(page.locator(".ss-grid__viewport")).toBeFocused();
    await page.keyboard.press("Control+s");
    await expect(page.getByText("1 项待同步", { exact: true })).toBeVisible();
    await expect(page.getByText("所有更改已自动实时同步")).toHaveCount(0);
    await enter(page, "独立文字", 2);
    await page.reload();
    await expect(links).toHaveCount(2);
    await expect(page.locator(".ss__status")).toHaveText("离线 · 2 项待同步");
    await editRemote(request, id, 1, "新标题");
    const remote = await snapshot(request, id);
    await context.setOffline(false);
    const panel = page.getByLabel("离线同步");
    await expect(panel).toContainText("整项冲突操作");
    await panel.getByText("比较本机和远端内容").click();
    await expect(panel).toContainText("B1");
    await expect(panel).toContainText(href);
    await expect(panel).toContainText("新标题");
    await expect(panel.getByRole("radio")).toHaveCount(0);
    expect((await snapshot(request, id)).artifact).toEqual(remote.artifact);
    await panel.getByRole("button", { name: keepLocal ? "保留我的修改" : "采用远端修改" }).click();
    const revision = remote.artifact.revision + 1 + Number(keepLocal);
    await expect(page.locator(".ss__status")).toHaveText("已同步 · revision " + revision);
    await expect(links).toHaveCount(keepLocal ? 2 : 0);
    const final = await snapshot(request, id);
    expect(final.artifact.revision).toBe(revision);
    const result = cells(final).sort((a, b) => a.column - b.column);
    expect(result.map(cell => cell.value)).toEqual(["目录", "新标题", "独立文字"]);
    expect(result.map(cell => cell.attrs.hyperlink)).toEqual(keepLocal ? [href, href, undefined] : [undefined, undefined, undefined]);
  });

  test("offline undo and redo survive refresh without submitting a canceled edit", async ({ page, context, request }) => {
    await open(page, id); await context.setOffline(true); await enter(page, "undo locally");
    await page.getByRole("button", { name: "撤销", exact: true }).click(); await expect(page.locator("[data-cell='0:0']")).toHaveText("");
    await page.reload(); await page.getByRole("button", { name: "重做", exact: true }).click(); await expect(page.locator("[data-cell='0:0']")).toHaveText("undo locally");
    await context.setOffline(false); await expect.poll(async () => cells(await snapshot(request, id))[0]?.value).toBe("undo locally");
    expect((await snapshot(request, id)).artifact.revision).toBe(2);
  });

  test("a viewer sees a local cell shift only after reconnect and follows undo without reloading", async ({ page, context, request, browser }) => {
    test.skip(!process.env.SHEET_TEST_KEY, "Requires distinct owner and viewer sessions");
    const viewer = "shift-readonly";
    const grant = await request.put(`${base}/${id}/collaborators/${viewer}`, { data: { role: "viewer" } });
    expect(grant.ok()).toBeTruthy();
    await editRemote(request, id, 0, "南山店", 1);
    await editRemote(request, id, 1, "福田店", 1);
    await open(page, id);
    const original = await snapshot(request, id);
    const session = sheetSession(viewer);
    session.storageState.origins[0].origin = new URL(page.url()).origin;
    const peer = await browser.newPage(session);
    const before = ["南山店", "福田店", "", ""];
    const after = ["", "", "南山店", "福田店"];
    try {
      await peer.goto(`./?doc=${id}&shared=1`);
      await expect(peer.getByRole("main", { name: "只读表格" })).toBeVisible();
      await expect(secondRow(peer)).toHaveText(before);
      let navigations = 0;
      peer.on("framenavigated", frame => { if (frame === peer.mainFrame()) navigations++; });
      await context.setOffline(true);
      await shiftStores(page);
      await expect(secondRow(peer)).toHaveText(before);
      expect((await snapshot(request, id)).artifact.revision).toBe(original.artifact.revision);
      await context.setOffline(false);
      await expect(secondRow(peer)).toHaveText(after);
      expect((await snapshot(request, id)).artifact.revision).toBe(original.artifact.revision + 1);
      await page.getByRole("button", { name: "撤销", exact: true }).click();
      await expect(secondRow(peer)).toHaveText(before);
      const restored = await snapshot(request, id);
      expect(restored.artifact.revision).toBe(original.artifact.revision + 2);
      expect(restored.artifact.payload).toEqual(original.artifact.payload);
      expect(navigations).toBe(0);
    } finally {
      await peer.close();
    }
  });

  for (const choice of ["local", "remote"] as const) test(`resolves an offline shift with the ${choice} choice without losing a concurrent rename`, async ({ page, context, request }) => {
    await editRemote(request, id, 0, "南山店", 1);
    await editRemote(request, id, 1, "福田店", 1);
    await open(page, id);
    await context.setOffline(true);
    await shiftStores(page);
    await editRemote(request, id, 1, "福田新店", 1);
    const remote = await snapshot(request, id);
    await context.setOffline(false);
    const panel = page.locator("[aria-label=离线同步]");
    await expect(panel).toContainText("发现同时编辑");
    expect((await snapshot(request, id)).artifact).toEqual(remote.artifact);
    const local = choice === "local";
    await panel.getByRole("button", { name: local ? "保留我的修改" : "采用远端修改" }).click();
    const expected = local ? ["", "", "南山店", "福田新店"] : ["南山店", "福田新店", "", ""];
    await expect(secondRow(page)).toHaveText(expected);
    await expect(panel).toHaveCount(0);
    const finalRevision = remote.artifact.revision + Number(local);
    await expect(page.locator(".ss__status")).toHaveText(`已同步 · revision ${finalRevision}`);
    const saved = await snapshot(request, id);
    expect(saved.artifact.revision).toBe(finalRevision);
    expect(cells(saved)).toHaveLength(2);
    await page.reload();
    await expect(secondRow(page)).toHaveText(expected);
  });
});
