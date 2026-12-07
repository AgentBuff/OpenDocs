import { expect, test, type Page, type APIRequestContext } from "@playwright/test";
import type { SnapshotEnvelope } from "@open-office/schema/artifact";
import { createDocumentFixture, deleteFixture, openDocument, waitForPersistedText, type DocumentFixture } from "../support/fixtures.js";
async function readModel(request: APIRequestContext, id: string) {
  const snapshot = await (await request.get(`http://127.0.0.1:8788/api/artifacts/${id}/snapshot`)).json() as SnapshotEnvelope;
  if (snapshot.artifact.payload.kind !== "document") throw new Error("not document");
  return snapshot.artifact.payload.data;
}
async function select(page: Page, start: number, end: number) {
  const editor = page.locator('.block-row__content[contenteditable="true"]').first(); await editor.focus();
  await editor.evaluate((element, offsets) => {
    const nodes: Text[] = []; const walker = document.createTreeWalker(element, NodeFilter.SHOW_TEXT); let node: Node | null;
    while ((node = walker.nextNode())) nodes.push(node as Text);
    const boundary = (offset: number): [Node, number] => { let consumed = 0; for (const item of nodes) { if (consumed + item.length >= offset) return [item, offset - consumed]; consumed += item.length; } throw new Error("missing offset"); };
    const range = document.createRange(); range.setStart(...boundary(offsets.start)); range.setEnd(...boundary(offsets.end));
    window.getSelection()?.removeAllRanges(); window.getSelection()?.addRange(range); document.dispatchEvent(new Event("selectionchange"));
  }, { start, end });
}
test.describe("inline hyperlinks, bookmarks and generated references", () => {
  let fixture: DocumentFixture;
  test.beforeEach(async ({ request, page }) => { fixture = await createDocumentFixture(request, "E2E references"); await openDocument(page, fixture.artifactId); await page.locator('.block-row__content[contenteditable="true"]').first().fill("A中🙂Z"); await waitForPersistedText(request, fixture.artifactId, "A中🙂Z"); });
  test.afterEach(async ({ request }) => { await deleteFixture(request, fixture); });

  test("partial Unicode links keep text, persist, edit, remove and undo", async ({ page, request }) => {
    const editor = page.locator('.block-row__content[contenteditable="true"]').first();
    await select(page, 1, 4); await page.keyboard.press("ControlOrMeta+k");
    const dialog = page.getByRole("dialog", { name: "文字超链接" });
    await dialog.getByLabel("链接地址", { exact: true }).fill("javascript:alert(1)"); await dialog.getByRole("button", { name: "确定", exact: true }).click();
    await expect(dialog.getByRole("alert")).toBeVisible();
    await dialog.getByLabel("链接地址", { exact: true }).fill("https://example.org/reference"); await dialog.getByRole("button", { name: "确定", exact: true }).click();
    await expect(editor.locator("a")).toHaveText("中🙂"); await expect(editor).toHaveText("A中🙂Z");
    await expect.poll(async () => (await readModel(request, fixture.artifactId)).blocks[0].content?.runs.find(run => run.style.link)?.start).toBe(1);
    await page.reload(); await expect(editor.locator("a")).toHaveAttribute("href", "https://example.org/reference");
    await select(page, 1, 4); await page.getByRole("button", { name: "文字链接", exact: true }).click();
    await expect(dialog.getByLabel("链接地址", { exact: true })).toHaveValue("https://example.org/reference");
    await dialog.getByRole("button", { name: "移除链接", exact: true }).click();
    await expect(editor.locator("a")).toHaveCount(0); await expect(editor).toHaveText("A中🙂Z");
    await page.getByRole("button", { name: "撤销", exact: true }).click(); await expect(editor.locator("a")).toHaveText("中🙂");
  });

  test("bookmarks and internal links preserve stable block targets through refresh", async ({ page, request }) => {
    await page.getByRole("button", { name: "书签与引用", exact: true }).click();
    const panel = page.getByRole("complementary", { name: "书签与引用" });
    await panel.getByLabel("书签名称", { exact: true }).fill("重点段落"); await panel.getByRole("button", { name: "添加书签", exact: true }).click();
    await expect.poll(async () => (await readModel(request, fixture.artifactId)).references.bookmarks.length).toBe(1);
    await select(page, 1, 4); await page.keyboard.press("ControlOrMeta+k");
    const dialog = page.getByRole("dialog", { name: "文字超链接" });
    await dialog.getByRole("combobox", { name: "链接到", exact: true }).selectOption("reference"); await dialog.getByRole("combobox", { name: "书签", exact: true }).selectOption({ label: "重点段落" }); await dialog.getByRole("button", { name: "确定", exact: true }).click();
    await expect.poll(async () => (await readModel(request, fixture.artifactId)).blocks[0].content?.runs.find(run => run.style.link)?.style.link?.type).toBe("reference");
    await page.reload(); await page.getByRole("button", { name: "书签与引用", exact: true }).click();
    await expect(panel.getByRole("button", { name: "重点段落", exact: true })).toBeEnabled();
    await panel.getByRole("button", { name: "删除书签 重点段落", exact: true }).click();
    await page.locator("a[data-inline-link]").click({ modifiers: [process.platform === "darwin" ? "Meta" : "Control"] });
    await expect(page.getByRole("alert")).toContainText("链接目标已删除");
  });

  test("captions derive numbering and cross references refresh without modifying their source text", async ({ page, request }) => {
    await page.getByRole("button", { name: "书签与引用", exact: true }).click();
    const panel = page.getByRole("complementary", { name: "书签与引用" });
    await panel.getByLabel("题注文字", { exact: true }).fill("示例标题"); await panel.getByRole("button", { name: "插入题注", exact: true }).click();
    await expect(page.locator('[data-reference-kind="caption"]')).toHaveText("图 1");
    await expect.poll(async () => (await readModel(request, fixture.artifactId)).references.captions.length).toBe(1);
    await panel.getByRole("combobox", { name: "引用目标", exact: true }).selectOption({ label: "图 1" }); await panel.getByRole("button", { name: "插入交叉引用", exact: true }).click();
    await expect(page.locator('[data-reference-kind="reference"]')).toHaveText("图 1");
    await expect.poll(async () => (await readModel(request, fixture.artifactId)).references.crossReferences.length).toBe(1);
    const model = await readModel(request, fixture.artifactId);
    expect(model.blocks.find(block => block.id === model.references.crossReferences[0].blockId)?.content?.text).toBe("参见");
    expect(model.blocks.find(block => block.id === model.references.captions[0].blockId)?.content?.text).toBe("示例标题");
    await page.reload(); await expect(page.locator('[data-reference-kind="reference"]')).toHaveText("图 1");
    await page.getByRole("button", { name: "书签与引用", exact: true }).click();
    await panel.getByRole("button", { name: `删除题注 ${model.references.captions[0].id}`, exact: true }).click();
    await expect(page.locator('[data-reference-kind="reference"]')).toHaveText("引用目标已删除");
    await page.getByRole("button", { name: "撤销", exact: true }).click();
    await expect(page.locator('[data-reference-kind="reference"]')).toHaveText("图 1");
  });
});
