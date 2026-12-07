import { expect, test, type APIRequestContext, type Page } from "@playwright/test";
import type { DocumentModel, SnapshotEnvelope } from "@open-office/schema/artifact";
import { createDocumentFixture, deleteFixture, openDocument } from "../support/fixtures.js";
const api = "http://127.0.0.1:8788/api/artifacts";
async function snapshot(request: APIRequestContext, id: string) {
  const response = await request.get(`${api}/${id}/snapshot`); expect(response.ok()).toBeTruthy();
  const value = await response.json() as SnapshotEnvelope;
  if (value.artifact.payload.kind !== "document") throw new Error("kind");
  return { revision: value.artifact.revision, model: value.artifact.payload.data };
}
async function seed(request: APIRequestContext, id: string) {
  const before = await snapshot(request, id); const first = before.model.blocks[0]; const transactionId = crypto.randomUUID();
  const payloads = [
    { type: "replaceBlockText", blockId: first.id, content: { text: "abc🙂", runs: [] } },
    { type: "insertBlock", index: 1, block: { ...first, id: "table", kind: { type: "table" }, content: null, data: { type: "table", data: { columns: [{ id: "c1", width: null }, { id: "c2", width: null }], rows: [{ id: "row", height: null, cells: [{ id: "a", content: { text: "beta", runs: [] } }, { id: "b", content: { text: "delta", runs: [] } }] }], mergedRanges: [] } } } },
    { type: "insertBlock", index: 2, block: { ...first, id: "last", content: { text: "tail", runs: [] } } },
  ];
  const response = await request.post(`${api}/${id}/transactions`, { headers: { "if-match": `"${before.revision}"`, "x-transaction-id": transactionId }, data: { protocolVersion: 1, transactionId, intentId: transactionId, artifactId: id, actorId: "mixed-test", baseRevision: before.revision, origin: "local", commands: payloads.map(payload => ({ commandId: crypto.randomUUID(), typeId: `document.${payload.type}`, payload })) } });
  expect(response.ok(), await response.text()).toBeTruthy(); return (await snapshot(request, id)).model;
}
async function saved(page: Page) { await expect(page.locator(".editor__status")).toHaveText("所有更改已保存"); }
const tableTexts = (model: DocumentModel) => { const block = model.blocks.find(block => block.id === "table")!; if (block.data.type !== "table") throw new Error("table"); return block.data.data.rows[0].cells.map(cell => cell.content.text); };
async function paste(page: Page, html: string) {
  await page.locator(".block-row__content").first().evaluate((element, html) => {
    const data = new DataTransfer(); data.setData("text/html", html); data.setData("text/plain", "rich content");
    element.dispatchEvent(new ClipboardEvent("paste", { clipboardData: data, bubbles: true, cancelable: true }));
  }, html);
}
test("body-to-table cut keeps the grid, refreshes durably and restores in one undo", async ({ page, request, context }) => {
  const fixture = await createDocumentFixture(request, "Mixed range cut");
  try {
    const before = await seed(request, fixture.artifactId);
    await context.grantPermissions(["clipboard-read", "clipboard-write"]);
    await openDocument(page, fixture.artifactId);
    await page.locator(".block-row__content").first().focus();
    await page.evaluate(() => {
      const first = document.querySelector(".block-row__content")!; const cell = document.querySelector('[data-table-cell-id="b"]')!;
      const range = document.createRange(); range.setStart(document.createTreeWalker(first, NodeFilter.SHOW_TEXT).nextNode()!, 1); range.setEnd(document.createTreeWalker(cell, NodeFilter.SHOW_TEXT).nextNode()!, 1);
      window.getSelection()!.removeAllRanges(); window.getSelection()!.addRange(range); document.dispatchEvent(new Event("selectionchange"));
    });
    await page.keyboard.press("ControlOrMeta+x");
    await expect(page.locator(".block-row__content").first()).toHaveText("a"); await saved(page);
    expect(await page.evaluate(() => navigator.clipboard.readText())).toBe("bc🙂\nbeta\td");
    const after = (await snapshot(request, fixture.artifactId)).model; expect(tableTexts(after)).toEqual(["", "elta"]);
    await page.reload(); await expect(page.locator('[data-table-cell-id="b"]')).toHaveText("elta");
    await page.getByRole("button", { name: "撤销", exact: true }).click(); await saved(page);
    expect((await snapshot(request, fixture.artifactId)).model).toEqual(before);
  } finally { await deleteFixture(request, fixture); }
});
test("whole-document HTML paste preserves formatted text, merged cells and image as one transaction", async ({ page, request }) => {
  const fixture = await createDocumentFixture(request, "Rich object paste");
  try {
    const before = await seed(request, fixture.artifactId); await openDocument(page, fixture.artifactId);
    await page.locator(".block-row__content").first().focus(); await page.keyboard.press("ControlOrMeta+a");
    const image = await page.evaluate(() => { const canvas = document.createElement("canvas"); canvas.width = 20; canvas.height = 10; canvas.getContext("2d")!.fillRect(0, 0, 20, 10); return canvas.toDataURL("image/png"); });
    await paste(page, `<h2>Pasted title</h2><p><strong>Before<img src="${image}" alt="Pasted square">After</strong></p><table><tr><td rowspan="2">Merged</td><td>B</td></tr><tr><td>C</td></tr></table>`);
    await expect(page.getByRole("img", { name: "Pasted square", exact: true })).toBeVisible(); await saved(page);
    const after = (await snapshot(request, fixture.artifactId)).model;
    expect(after.blocks.filter(block => block.kind.type === "image")).toHaveLength(1);
    const table = after.blocks.find(block => block.data.type === "table")!; if (table.data.type !== "table") throw new Error("table");
    expect(table.data.data.mergedRanges).toHaveLength(1); expect(table.data.data.rows[1].cells[1].content.text).toBe("C");
    await page.reload(); await expect(page.getByRole("img", { name: "Pasted square", exact: true })).toBeVisible();
    await page.getByRole("button", { name: "撤销", exact: true }).click(); await saved(page);
    expect((await snapshot(request, fixture.artifactId)).model).toEqual(before);
  } finally { await deleteFixture(request, fixture); }
});
test("image upload failure leaves the complete rich-paste source and revision intact", async ({ page, request }) => {
  const fixture = await createDocumentFixture(request, "Failed rich paste");
  try {
    await seed(request, fixture.artifactId); const before = await snapshot(request, fixture.artifactId); await openDocument(page, fixture.artifactId);
    await page.route(`**/api/artifacts/${fixture.artifactId}/assets`, route => route.fulfill({ status: 503, contentType: "application/json", body: '{"error":"image upload unavailable"}' }));
    await page.locator(".block-row__content").first().focus(); await page.keyboard.press("ControlOrMeta+a");
    const image = await page.evaluate(() => { const canvas = document.createElement("canvas"); return canvas.toDataURL("image/png"); });
    await paste(page, `<p>Replacement</p><img src="${image}">`);
    await expect(page.getByRole("alert")).toContainText("HTTP 503");
    expect(await snapshot(request, fixture.artifactId)).toEqual(before); await expect(page.locator('[data-table-cell-id="b"]')).toHaveText("delta");
  } finally { await deleteFixture(request, fixture); }
});
