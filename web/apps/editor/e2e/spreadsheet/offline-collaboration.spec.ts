import { expect, test, type APIRequestContext, type Page } from "@playwright/test";
import type { SnapshotEnvelope } from "@open-office/schema/artifact";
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
  await page.goto(`/?doc=${id}`); await expect(page.locator("[data-cell='0:0']")).toBeVisible();
  await expect(page.locator("html")).toHaveAttribute("data-offline-shell", "ready");
}
async function enter(page: Page, text: string, column = 0) {
  await page.locator(`[data-cell='0:${column}']`).dblclick();
  const editor = page.locator("input.ss-grid__editor"); await editor.fill(text); await editor.press("Enter");
  await expect(page.locator(`[data-cell='0:${column}']`)).toHaveText(text.startsWith("=") ? "7" : text);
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
    await page.close(); const reopened = await context.newPage(); await reopened.goto(`/?doc=${id}`);
    await expect(reopened.locator("[data-cell='0:0']")).toHaveText("local value");
    await context.setOffline(false);
    await expect.poll(async () => cells(await snapshot(request, id)).find(cell => cell.column === 0)?.value).toBe("local value");
    await expect(reopened.locator("[aria-label=离线同步]")).toHaveCount(0);
    expect((await snapshot(request, id)).artifact.revision).toBe(3);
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
    await panel.getByText("比较本机和远端内容").click(); await expect(panel).toContainText("local A1"); await expect(panel).toContainText("remote A1");
    await panel.getByRole("button", { name: choice === "local" ? "保留我的修改" : "采用远端修改" }).click();
    await expect.poll(async () => cells(await snapshot(request, id)).find(cell => cell.column === 0)?.value).toBe(choice === "local" ? "local A1" : "remote A1");
    await expect.poll(async () => cells(await snapshot(request, id)).find(cell => cell.column === 1)?.value).toBe("local B1");
  });

  test("offline undo and redo survive refresh without submitting a canceled edit", async ({ page, context, request }) => {
    await open(page, id); await context.setOffline(true); await enter(page, "undo locally");
    await page.getByRole("button", { name: "撤销", exact: true }).click(); await expect(page.locator("[data-cell='0:0']")).toHaveText("");
    await page.reload(); await page.getByRole("button", { name: "重做", exact: true }).click(); await expect(page.locator("[data-cell='0:0']")).toHaveText("undo locally");
    await context.setOffline(false); await expect.poll(async () => cells(await snapshot(request, id))[0]?.value).toBe("undo locally");
    expect((await snapshot(request, id)).artifact.revision).toBe(2);
  });
});
