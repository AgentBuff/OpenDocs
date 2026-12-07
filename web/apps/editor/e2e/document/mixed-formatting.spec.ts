import { expect, test, type APIRequestContext, type Page } from "@playwright/test";
import type { SnapshotEnvelope, DocumentCommand } from "@open-office/schema/artifact";
import { createDocumentFixture, deleteFixture, openDocument, type DocumentFixture } from "../support/fixtures.js";
const endpoint = "http://127.0.0.1:8788/api/artifacts";
async function model(request: APIRequestContext, id: string) {
  const value = await (await request.get(`${endpoint}/${id}/snapshot`)).json() as SnapshotEnvelope;
  if (value.artifact.payload.kind !== "document") throw new Error("not document"); return { data: value.artifact.payload.data, revision: value.artifact.revision };
}
async function select(page: Page, first: string, last: string, start = 1, end = 2) {
  await page.locator(first).first().focus();
  await page.evaluate(({ first, last, start, end }) => {
    const a = document.createTreeWalker(document.querySelector(first)!, NodeFilter.SHOW_TEXT).nextNode()!;
    const b = document.createTreeWalker(document.querySelector(last)!, NodeFilter.SHOW_TEXT).nextNode()!;
    const range = document.createRange(); range.setStart(a, start); range.setEnd(b, end);
    window.getSelection()?.removeAllRanges(); window.getSelection()?.addRange(range); document.dispatchEvent(new Event("selectionchange"));
  }, { first, last, start, end });
}
test.describe("Mixed paragraph and table inline formatting", () => {
  let fixture: DocumentFixture;
  test.beforeEach(async ({ request }) => {
    fixture = await createDocumentFixture(request, "E2E mixed formatting"); const current = await model(request, fixture.artifactId); const base = current.data.blocks[0];
    const commands: DocumentCommand[] = [{ type: "replaceBlockText", blockId: base.id, content: { text: "before", runs: [] } }, { type: "insertBlock", index: 1, block: { ...base, id: "table", kind: { type: "table" }, content: null, data: { type: "table", data: { columns: [{ id: "c", width: null }], rows: [{ id: "r", height: null, cells: [{ id: "cell", content: { text: "cell text", runs: [] } }] }], mergedRanges: [] } } } }, { type: "insertBlock", index: 2, block: { ...base, id: "last", content: { text: "after", runs: [] } } }];
    const transactionId = crypto.randomUUID(); const result = await request.post(`${endpoint}/${fixture.artifactId}/transactions`, { headers: { "if-match": `"${current.revision}"`, "x-transaction-id": transactionId }, data: { protocolVersion: 1, artifactId: fixture.artifactId, baseRevision: current.revision, transactionId, intentId: crypto.randomUUID(), origin: "local", actorId: "mixed-fixture", commands: commands.map(payload => ({ commandId: crypto.randomUUID(), typeId: `document.${payload.type}`, payload })) } }); expect(result.ok(), await result.text()).toBeTruthy();
  });
  test.afterEach(async ({ request }) => deleteFixture(request, fixture));
  for (const direction of ["body-to-cell", "cell-to-body"] as const) test(`${direction} formats both partial endpoints and one undo restores them`, async ({ page, request }) => {
    await openDocument(page, fixture.artifactId);
    const body = ".block-row__content"; const cell = '[data-table-cell-id="cell"]'; const after = '[data-block-id="last"] .block-row__content';
    await select(page, direction === "body-to-cell" ? body : cell, direction === "body-to-cell" ? cell : after);
    const toolbar = page.getByRole("toolbar", { name: "文档工具栏", exact: true }); await toolbar.getByRole("button", { name: "加粗", exact: true }).click();
    await expect(page.locator(direction === "body-to-cell" ? cell : after).locator("strong")).toHaveText(direction === "body-to-cell" ? "ce" : "af");
    await expect(page.locator(direction === "body-to-cell" ? body : cell).first().locator("strong")).toHaveText(direction === "body-to-cell" ? "efore" : "ell text");
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    await toolbar.getByRole("button", { name: "撤销", exact: true }).click();
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    expect((await model(request, fixture.artifactId)).data.blocks.filter(block => block.content).every(block => block.content!.runs.every(run => !run.style.bold))).toBe(true);
    await expect(page.locator(cell).locator("strong")).toHaveCount(0);
  });
  test("whole-document formatting includes table cells and survives reload", async ({ page }) => {
    await openDocument(page, fixture.artifactId); await page.locator(".block-row__content").first().press("ControlOrMeta+a");
    await page.getByRole("toolbar", { name: "文档工具栏", exact: true }).getByRole("button", { name: "加粗", exact: true }).click();
    await expect(page.locator('[data-table-cell-id="cell"] strong')).toHaveText("cell text");
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存"); await page.reload();
    await expect(page.locator('[data-table-cell-id="cell"] strong')).toHaveText("cell text");
  });
});
