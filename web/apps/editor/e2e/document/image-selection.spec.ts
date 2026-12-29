import { expect, test, type APIRequestContext, type Page } from "@playwright/test";
import type { DocumentCommand, SnapshotEnvelope } from "@open-office/schema/artifact";
import { createDocumentFixture, deleteFixture, openDocument } from "../support/fixtures.js";

const endpoint = "http://127.0.0.1:8788/api/artifacts";
async function readModel(request: APIRequestContext, id: string) {
  const response = await request.get(`${endpoint}/${id}/snapshot`);
  expect(response.ok()).toBeTruthy();
  const snapshot = await response.json() as SnapshotEnvelope;
  if (snapshot.artifact.payload.kind !== "document") throw new Error("not document");
  return { revision: snapshot.artifact.revision, model: snapshot.artifact.payload.data };
}
async function seed(request: APIRequestContext, id: string, cross = false) {
  const current = await readModel(request, id);
  const first = current.model.blocks[0];
  const commands: DocumentCommand[] = [{ type: "replaceBlockText", blockId: first.id, content: { text: "abcdef", runs: [] } }];
  if (cross) commands.push({ type: "insertBlock", index: 1, block: { ...first, id: "last", content: { text: "uvwxyz", runs: [] } } });
  const transactionId = crypto.randomUUID();
  const response = await request.post(`${endpoint}/${id}/transactions`, {
    headers: { "if-match": `"${current.revision}"`, "x-transaction-id": transactionId },
    data: { protocolVersion: 1, artifactId: id, baseRevision: current.revision, transactionId, intentId: crypto.randomUUID(), actorId: "image-fixture", origin: "local", commands: commands.map(payload => ({ commandId: crypto.randomUUID(), typeId: `document.${payload.type}`, payload })) },
  });
  expect(response.ok(), await response.text()).toBeTruthy();
  return (await readModel(request, id)).model;
}
async function select(page: Page, start: number, end: number, cross = false) {
  const first = page.locator(".block-row__content").first();
  await expect(first).toHaveText("abcdef");
  await first.focus();
  await first.evaluate((element, { start, end, cross }) => {
    const startText = document.createTreeWalker(element, NodeFilter.SHOW_TEXT).nextNode()!;
    const endRoot = cross ? document.querySelectorAll(".block-row__content")[1] : element;
    const endText = document.createTreeWalker(endRoot, NodeFilter.SHOW_TEXT).nextNode()!;
    const range = document.createRange(); range.setStart(startText, start); range.setEnd(endText, end);
    window.getSelection()?.removeAllRanges(); window.getSelection()?.addRange(range);
    document.dispatchEvent(new Event("selectionchange"));
  }, { start, end, cross });
}
async function pasteImage(page: Page) {
  await page.locator(".block-row__content").first().evaluate(element => {
    const clipboardData = new DataTransfer();
    clipboardData.items.add(new File(['<svg xmlns="http://www.w3.org/2000/svg" width="20" height="20"><rect width="20" height="20" fill="blue"/></svg>'], "paste.svg", { type: "image/svg+xml" }));
    element.dispatchEvent(new ClipboardEvent("paste", { bubbles: true, cancelable: true, clipboardData }));
  });
}

for (const cross of [false, true]) {
  test(`pasted image replaces ${cross ? "cross-paragraph" : "single-paragraph"} selection and one undo restores the source`, async ({ page, request }) => {
    const fixture = await createDocumentFixture(request, "E2E image selection");
    try {
      const before = await seed(request, fixture.artifactId, cross);
      await openDocument(page, fixture.artifactId);
      await select(page, 2, cross ? 2 : 4, cross);
      await pasteImage(page);
      await expect(page.locator(".block-image")).toBeVisible();
      await expect(page.locator(".block-row__content")).toHaveText(["ab", cross ? "wxyz" : "ef"]);
      await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
      const after = (await readModel(request, fixture.artifactId)).model;
      expect(after.root.map(id => after.blocks.find(block => block.id === id)?.content?.text)).toEqual(["ab", undefined, cross ? "wxyz" : "ef"]);
      expect(after.root.map(id => after.blocks.find(block => block.id === id)?.kind.type)).toEqual(["paragraph", "image", "paragraph"]);
      await page.getByRole("button", { name: "撤销", exact: true }).click();
      await expect.poll(async () => (await readModel(request, fixture.artifactId)).model).toEqual(before);
      await page.getByRole("button", { name: "重做", exact: true }).click();
      await expect.poll(async () => (await readModel(request, fixture.artifactId)).model).toEqual(after);
      await page.reload();
      await expect(page.locator(".block-image img")).toBeVisible();
      await expect(page.locator(".block-row__content")).toHaveText(["ab", cross ? "wxyz" : "ef"]);
    } finally { await deleteFixture(request, fixture); }
  });
}

test("moving the caret during upload does not retarget the captured image paste", async ({ page, request }) => {
  const fixture = await createDocumentFixture(request, "E2E image captured caret");
  let resume = () => {};
  try {
    await seed(request, fixture.artifactId);
    await openDocument(page, fixture.artifactId);
    await select(page, 2, 2);
    let received = () => {};
    const uploaded = new Promise<void>(resolve => { received = resolve; });
    const blocked = new Promise<void>(resolve => { resume = resolve; });
    await page.route(`**/api/artifacts/${fixture.artifactId}/assets`, async route => { received(); await blocked; await route.continue(); });
    await pasteImage(page);
    await uploaded;
    await select(page, 6, 6);
    resume();
    await expect(page.locator(".block-image")).toBeVisible();
    await expect(page.locator(".block-row__content")).toHaveText(["ab", "cdef"]);
  } finally { resume(); await deleteFixture(request, fixture); }
});

test("an intervening text edit rejects the pending image paste without losing either text range", async ({ page, request }) => {
  const fixture = await createDocumentFixture(request, "E2E stale image paste");
  let resume = () => {};
  try {
    await seed(request, fixture.artifactId);
    await openDocument(page, fixture.artifactId);
    await select(page, 2, 4);
    let received = () => {};
    const uploaded = new Promise<void>(resolve => { received = resolve; });
    const blocked = new Promise<void>(resolve => { resume = resolve; });
    await page.route(`**/api/artifacts/${fixture.artifactId}/assets`, async route => { received(); await blocked; await route.continue(); });
    await pasteImage(page);
    await uploaded;
    await select(page, 6, 6);
    await page.keyboard.type("NEW");
    await expect(page.locator(".block-row__content")).toHaveText("abcdefNEW");
    resume();
    await expect(page.getByRole("alert")).toContainText("图片上传期间文档已更改");
    await expect(page.locator(".block-image")).toHaveCount(0);
    await expect(page.locator(".block-row__content")).toHaveText("abcdefNEW");
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    await page.reload();
    await expect(page.locator(".block-row__content")).toHaveText("abcdefNEW");
    await expect(page.locator(".block-image")).toHaveCount(0);
  } finally { resume(); await deleteFixture(request, fixture); }
});

test("a failed image upload leaves the selected source text unchanged", async ({ page, request }) => {
  const fixture = await createDocumentFixture(request, "E2E failed image paste");
  try {
    const before = await seed(request, fixture.artifactId);
    await openDocument(page, fixture.artifactId);
    await select(page, 2, 4);
    await page.route(`**/api/artifacts/${fixture.artifactId}/assets`, route => route.fulfill({ status: 503, contentType: "application/json", body: JSON.stringify({ message: "upload unavailable" }) }));
    await pasteImage(page);
    await expect(page.getByRole("alert")).toBeVisible();
    await expect(page.locator(".block-row__content")).toHaveText("abcdef");
    await expect(page.locator(".block-image")).toHaveCount(0);
    expect((await readModel(request, fixture.artifactId)).model).toEqual(before);
  } finally { await deleteFixture(request, fixture); }
});
