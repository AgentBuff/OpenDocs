import { expect, test, type APIRequestContext, type Page } from "@playwright/test";
import type { DocumentCommand, SnapshotEnvelope } from "@open-office/schema/artifact";
import { createDocumentFixture, deleteFixture, openDocument, type DocumentFixture } from "../support/fixtures.js";

const endpoint = "http://127.0.0.1:8788/api/artifacts";
async function readModel(request: APIRequestContext, id: string) {
  const response = await request.get(`${endpoint}/${id}/snapshot`);
  const snapshot = await response.json() as SnapshotEnvelope;
  if (snapshot.artifact.payload.kind !== "document") throw new Error("not a document");
  return { revision: snapshot.artifact.revision, model: snapshot.artifact.payload.data };
}
async function seed(request: APIRequestContext, id: string) {
  const current = await readModel(request, id);
  const first = current.model.blocks[0];
  const commands: DocumentCommand[] = [
    { type: "replaceBlockText", blockId: first.id, content: { text: "abc", runs: [] } },
    { type: "insertBlock", index: 1, block: { ...first, id: "second", content: { text: "def", runs: [] } } },
    { type: "insertBlock", index: 2, block: { ...first, id: "unselected", content: { text: "untouched", runs: [] } } },
  ];
  const transactionId = crypto.randomUUID();
  const response = await request.post(`${endpoint}/${id}/transactions`, {
    headers: { "if-match": `"${current.revision}"`, "x-transaction-id": transactionId },
    data: { protocolVersion: 1, artifactId: id, baseRevision: current.revision, transactionId, intentId: crypto.randomUUID(), actorId: "context-settings", origin: "local", commands: commands.map(payload => ({ commandId: crypto.randomUUID(), typeId: `document.${payload.type}`, payload })) },
  });
  expect(response.ok(), await response.text()).toBeTruthy();
  return (await readModel(request, id)).model;
}
async function select(page: Page, start: number, end: number, second = false) {
  await page.locator(".block-row__content").first().focus();
  await page.evaluate(({ start, end, second }) => {
    const roots = document.querySelectorAll(".block-row__content");
    const firstText = document.createTreeWalker(roots[0], NodeFilter.SHOW_TEXT).nextNode()!;
    const lastText = document.createTreeWalker(roots[second ? 1 : 0], NodeFilter.SHOW_TEXT).nextNode()!;
    const range = document.createRange(); range.setStart(firstText, start); range.setEnd(lastText, end);
    window.getSelection()?.removeAllRanges(); window.getSelection()?.addRange(range);
    document.dispatchEvent(new Event("selectionchange"));
  }, { start, end, second });
}
async function openMenu(page: Page, item: string) {
  const point = await page.evaluate(() => {
    const rect = window.getSelection()!.getRangeAt(0).getClientRects()[0];
    return { x: rect.x + Math.max(rect.width / 2, 0.2), y: rect.y + rect.height / 2 };
  });
  await page.mouse.click(point.x, point.y, { button: "right" });
  await page.getByRole("menuitem", { name: item, exact: true }).click();
}

test.describe("Document context settings", () => {
  let fixture: DocumentFixture;
  test.beforeEach(async ({ request }) => { fixture = await createDocumentFixture(request, "E2E context settings"); await seed(request, fixture.artifactId); });
  test.afterEach(async ({ request }) => { await deleteFixture(request, fixture); });

  test("paragraph settings target the clicked paragraph without a text selection", async ({ page, request }) => {
    const before = (await readModel(request, fixture.artifactId)).model;
    await openDocument(page, fixture.artifactId); await select(page, 1, 1);
    await openMenu(page, "段落设置");
    const dialog = page.getByRole("dialog", { name: "段落", exact: true });
    await dialog.getByLabel("对齐方式").selectOption("center");
    await dialog.getByRole("button", { name: "确定", exact: true }).click();
    await expect.poll(async () => (await readModel(request, fixture.artifactId)).model.blocks.map(block => block.presentation.align)).toEqual(["center", "left", "left"]);
    await page.getByRole("button", { name: "撤销", exact: true }).click();
    await expect.poll(async () => (await readModel(request, fixture.artifactId)).model).toEqual(before);
  });

  test("paragraph settings retain a cross-paragraph target while the dialog takes focus", async ({ page, request }) => {
    const before = (await readModel(request, fixture.artifactId)).model;
    await openDocument(page, fixture.artifactId); await select(page, 1, 2, true);
    await openMenu(page, "段落设置");
    const dialog = page.getByRole("dialog", { name: "段落", exact: true });
    await dialog.getByLabel("对齐方式").selectOption("right");
    await dialog.getByRole("spinbutton", { name: "段前", exact: true }).fill("12");
    await dialog.getByRole("button", { name: "确定", exact: true }).click();
    await expect.poll(async () => (await readModel(request, fixture.artifactId)).model.blocks.map(block => [block.presentation.align, block.presentation.spacingBefore])).toEqual([["right", 12], ["right", 12], ["left", 0]]);
    await page.reload(); await expect(page.locator(".block-row__content").nth(1)).toHaveCSS("text-align", "right");
    await page.getByRole("button", { name: "撤销", exact: true }).click();
    await expect.poll(async () => (await readModel(request, fixture.artifactId)).model).toEqual(before);
  });

  test("font settings preserve partial cross-paragraph ranges and apply one undoable batch", async ({ page, request }) => {
    const before = (await readModel(request, fixture.artifactId)).model;
    await openDocument(page, fixture.artifactId); await select(page, 1, 2, true);
    await openMenu(page, "字体设置");
    const dialog = page.getByRole("dialog", { name: "字体设置", exact: true });
    await dialog.getByRole("combobox", { name: "字体", exact: true }).click();
    await page.getByRole("option", { name: "思源黑体", exact: true }).click();
    await dialog.getByRole("spinbutton", { name: "字号", exact: true }).fill("24");
    await dialog.getByLabel("加粗", { exact: true }).check();
    await dialog.getByRole("button", { name: "确定", exact: true }).click();
    await expect(page.locator(".block-row__content strong")).toHaveText(["bc", "de"]);
    await expect.poll(async () => (await readModel(request, fixture.artifactId)).model.blocks.slice(0, 2).map(block => block.content?.runs.some(run => run.style.fontFamily === '"Noto Sans SC", sans-serif' && run.style.fontSize === 24 && run.style.bold))).toEqual([true, true]);
    await page.reload(); await expect(page.locator(".block-row__content strong")).toHaveText(["bc", "de"]);
    await page.getByRole("button", { name: "撤销", exact: true }).click();
    await expect.poll(async () => (await readModel(request, fixture.artifactId)).model).toEqual(before);
  });

  test("font settings at a caret only style subsequent input and cancel changes nothing", async ({ page, request }) => {
    const before = await readModel(request, fixture.artifactId);
    await openDocument(page, fixture.artifactId); await select(page, 1, 1);
    await openMenu(page, "字体设置");
    let dialog = page.getByRole("dialog", { name: "字体设置", exact: true });
    await dialog.getByLabel("加粗", { exact: true }).check(); await dialog.getByRole("button", { name: "取消", exact: true }).click();
    expect(await readModel(request, fixture.artifactId)).toEqual(before);
    await openMenu(page, "字体设置"); dialog = page.getByRole("dialog", { name: "字体设置", exact: true });
    await dialog.getByLabel("加粗", { exact: true }).check(); await dialog.getByRole("button", { name: "确定", exact: true }).click();
    expect(await readModel(request, fixture.artifactId)).toEqual(before);
    await page.keyboard.type("X");
    await expect(page.locator(".block-row__content").first()).toHaveText("aXbc");
    await expect(page.locator(".block-row__content strong")).toHaveText("X");
    await expect.poll(async () => (await readModel(request, fixture.artifactId)).model.blocks[0].content?.text).toBe("aXbc");
    await page.reload(); await expect(page.locator(".block-row__content strong")).toHaveText("X");
  });

  test("context comment captures the canonical selected range without changing the document snapshot", async ({ page, request }) => {
    const before = await readModel(request, fixture.artifactId);
    await openDocument(page, fixture.artifactId); await select(page, 1, 3);
    await openMenu(page, "批注");
    const panel = page.getByRole("complementary", { name: "文档审阅" });
    await expect(panel).toContainText("已选择1段“bc”");
    await panel.getByPlaceholder("评论内容，可使用 @用户ID").fill("selected context comment");
    await panel.getByRole("button", { name: "添加评论", exact: true }).click();
    await expect(panel).toContainText("selected context comment");
    const response = await request.get(`${endpoint}/${fixture.artifactId}/reviews`);
    const review = await response.json() as { threads: Array<{ anchor: { version: 2; ranges: Array<{ blockId: string; start: number; end: number }>; revision: number } }> };
    expect(review.threads[0].anchor).toEqual({ version: 2, ranges: [{ blockId: before.model.root[0], start: 1, end: 3 }], revision: before.revision });
    expect(await readModel(request, fixture.artifactId)).toEqual(before);
    await page.reload(); await page.getByRole("button", { name: "审阅", exact: true }).click();
    await expect(page.getByRole("complementary", { name: "文档审阅" })).toContainText("selected context comment");
  });
});
