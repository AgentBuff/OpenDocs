import { expect, test, type Page } from "@playwright/test";
import { createDocumentFixture, deleteFixture, openDocument, type DocumentFixture } from "../support/fixtures.js";
import { blockMenuTrigger } from "../support/selectors.js";

test.describe("Document context menu actions", () => {
  let fixture: DocumentFixture;
  test.beforeEach(async ({ request }) => { fixture = await createDocumentFixture(request, "E2E parity context actions"); });
  test.afterEach(async ({ request }) => { await deleteFixture(request, fixture); });

  test("context rich paste replaces its captured range, clears formatting and undoes atomically", async ({ page, context }) => {
    await context.grantPermissions(["clipboard-read", "clipboard-write"]);
    await openDocument(page, fixture.artifactId);
    const editor = page.locator(".block-row__content").first();
    await editor.click(); await page.keyboard.type("prefix old suffix");
    await selectOffsets(page, ".block-row__content", 7, 10);
    await page.evaluate(() => navigator.clipboard.write([new ClipboardItem({
      "text/plain": new Blob(["NEW"], { type: "text/plain" }), "text/html": new Blob(["<b>NEW</b>"], { type: "text/html" }),
    })]));
    await rightClickSelection(page); await page.getByRole("menuitem", { name: "粘贴", exact: true }).click();
    await expect(editor).toHaveText("prefix NEW suffix"); await expect(editor.locator("strong")).toHaveText("NEW");
    await page.keyboard.press("ControlOrMeta+z"); await expect(editor).toHaveText("prefix old suffix");
    await expect(page.getByRole("button", { name: "重做", exact: true })).toBeEnabled();
    await page.keyboard.press("ControlOrMeta+Shift+z"); await expect(editor.locator("strong")).toHaveText("NEW");
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    await selectOffsets(page, ".block-row__content", 7, 10);
    await rightClickSelection(page); await page.getByRole("menuitem", { name: "清除格式", exact: true }).click();
    await expect(editor.locator("strong")).toHaveCount(0); await expect(editor).toHaveText("prefix NEW suffix");
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    await page.reload(); await expect(editor).toHaveText("prefix NEW suffix"); await expect(editor.locator("strong")).toHaveCount(0);
  });

  test("context plain paste ignores HTML marks and denied reads preserve the source", async ({ page, context }) => {
    await context.grantPermissions(["clipboard-read", "clipboard-write"]);
    await openDocument(page, fixture.artifactId);
    const editor = page.locator(".block-row__content").first();
    await editor.click(); await page.keyboard.type("keep");
    await selectOffsets(page, ".block-row__content", 0, 4);
    await page.evaluate(() => navigator.clipboard.write([new ClipboardItem({
      "text/plain": new Blob(["plain"], { type: "text/plain" }), "text/html": new Blob(["<b>plain</b>"], { type: "text/html" }),
    })]));
    await rightClickSelection(page); await page.getByRole("menuitem", { name: "仅文本粘贴", exact: true }).click();
    await expect(editor).toHaveText("plain"); await expect(editor.locator("strong")).toHaveCount(0);
    await selectOffsets(page, ".block-row__content", 0, 5);
    await page.evaluate(() => Object.defineProperty(navigator, "clipboard", { configurable: true, value: { read: async () => { throw new Error("denied"); } } }));
    await rightClickSelection(page); await page.getByRole("menuitem", { name: "粘贴", exact: true }).click();
    await expect(page.getByRole("alert")).toBeVisible(); await expect(editor).toHaveText("plain");
  });

  test("link blocks expose the saved target and permit validated editing without replacing their text", async ({ page }) => {
    await openDocument(page, fixture.artifactId);
    const editor = page.locator(".block-row__content").first();
    await editor.click(); await page.keyboard.type("reference");
    await blockMenuTrigger(page, "打开块菜单").click();
    page.once("dialog", (dialog) => dialog.accept("https://example.com/first"));
    await page.getByRole("menuitem", { name: "链接块", exact: true }).click();
    const link = page.locator(".block-link-controls a");
    await expect(link).toHaveAttribute("href", "https://example.com/first");
    await expect(link).toHaveAttribute("target", "_blank");
    await page.getByRole("button", { name: "编辑链接", exact: true }).click();
    await page.getByRole("textbox", { name: "链接地址", exact: true }).fill("javascript:alert(1)");
    await page.getByRole("button", { name: "保存链接", exact: true }).click();
    await expect(page.getByRole("alert")).toContainText("完整");
    await page.getByRole("textbox", { name: "链接地址", exact: true }).fill("https://example.com/updated");
    await page.getByRole("button", { name: "保存链接", exact: true }).click();
    await expect(link).toHaveAttribute("href", "https://example.com/updated");
    await expect(editor).toHaveText("reference"); await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    await page.reload(); await expect(link).toHaveAttribute("href", "https://example.com/updated"); await expect(editor).toHaveText("reference");
  });

  test("table context paste replaces only selected characters and supports grid alignment", async ({ page, context }) => {
    await context.grantPermissions(["clipboard-read", "clipboard-write"]);
    await openDocument(page, fixture.artifactId);
    await blockMenuTrigger(page, "插入块").click(); await page.getByLabel("插入表格").click();
    await page.getByRole("gridcell", { name: "2行2列表格" }).click();
    const cell = page.locator(".block-table__cell").first();
    await cell.click(); await page.keyboard.type("abcde");
    await selectOffsets(page, ".block-table__cell", 1, 4);
    await page.evaluate(() => navigator.clipboard.writeText("NEW"));
    await rightClickSelection(page); await page.getByRole("menuitem", { name: "粘贴", exact: true }).click();
    await expect(cell).toHaveText("aNEWe");
    await page.getByRole("button", { name: "选择第 1 行", exact: true }).click({ button: "right" });
    await page.getByRole("menuitem", { name: "单元格对齐方式", exact: true }).hover();
    await page.getByRole("menuitem", { name: "居中对齐", exact: true }).click();
    await expect(cell).toHaveCSS("text-align", "center");
    await expect(page.locator(".block-table__cell").nth(1)).toHaveCSS("text-align", "center");
    await expect(page.locator(".block-table__cell").nth(2)).not.toHaveCSS("text-align", "center");
  });
});

async function selectOffsets(page: Page, selector: string, start: number, end: number) {
  await page.locator(selector).first().evaluate((element, offsets) => {
    const walker = document.createTreeWalker(element, NodeFilter.SHOW_TEXT);
    let node: Node | null; let position = 0;
    const range = document.createRange();
    let setStart = false;
    while ((node = walker.nextNode())) {
      const length = node.textContent?.length ?? 0;
      if (!setStart && offsets.start <= position + length) { range.setStart(node, offsets.start - position); setStart = true; }
      if (offsets.end <= position + length) { range.setEnd(node, offsets.end - position); break; }
      position += length;
    }
    const selection = window.getSelection(); selection?.removeAllRanges(); selection?.addRange(range);
  }, { start, end });
}

async function rightClickSelection(page: Page) {
  const point = await page.evaluate(() => {
    const range = window.getSelection()?.getRangeAt(0);
    if (!range) throw new Error("Expected a text selection");
    const rect = range.getBoundingClientRect();
    return { x: rect.x + rect.width / 2, y: rect.y + rect.height / 2 };
  });
  await page.mouse.click(point.x, point.y, { button: "right" });
}
