import { expect, test, type Page } from "@playwright/test";
import { createDocumentFixture, deleteFixture, openDocument, waitForPersistedText, type DocumentFixture } from "../support/fixtures.js";
import { blockMenuTrigger } from "../support/selectors.js";

test.describe("Document visible content and clipboard integrity", () => {
  let fixture: DocumentFixture;
  test.beforeEach(async ({ request }) => { fixture = await createDocumentFixture(request, "E2E parity content integrity"); });
  test.afterEach(async ({ request }) => { await deleteFixture(request, fixture); });

  for (const kind of ["todo", "link"] as const) {
    test(`${kind} text and inline marks remain visible after reload`, async ({ page, request }) => {
      await openDocument(page, fixture.artifactId);
      const first = page.locator(".block-row__content").first();
      const editor = kind === "link" ? page.locator(".block-row--link .block-row__content") : first;
      await first.click();
      if (kind === "link") {
        await page.keyboard.type("previous paragraph");
        await blockMenuTrigger(page, "打开块菜单").click();
        await page.getByRole("menuitem", { name: "链接块", exact: true }).click();
        const dialog = page.getByRole("dialog", { name: "插入链接块" });
        await dialog.getByRole("textbox", { name: "显示标题" }).fill("retained content");
        await dialog.getByRole("textbox", { name: "链接地址" }).fill("https://example.com");
        await dialog.getByRole("button", { name: "确定" }).click();
        await expect(dialog).toHaveCount(0);
        await expect(editor).toHaveText("retained content");
        await waitForPersistedText(request, fixture.artifactId, "retained content");
        // Select the title itself, not the link controls or the empty area to its right.
        await editor.getByText("retained content", { exact: true }).click({ clickCount: 3 });
      } else {
        await page.keyboard.type("retained content");
        await editor.press("Home");
        await editor.press("Shift+End");
      }
      await expect(editor).toBeFocused();
      await expect.poll(() => editor.evaluate(node => {
        const selection = window.getSelection();
        return selection && node.contains(selection.anchorNode) && node.contains(selection.focusNode)
          ? selection.toString() : "";
      })).toBe("retained content");
      await page.keyboard.press("ControlOrMeta+b");
      await expect(editor.locator("strong")).toHaveText("retained content");
      if (kind === "todo") await page.getByRole("button", { name: "待办事项", exact: true }).click();
      await waitForPersistedText(request, fixture.artifactId, "retained content");
      await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
      await page.reload();
      await expect(page.locator(`.block-row--${kind} .block-row__content`)).toHaveText("retained content");
      await expect(page.locator(`.block-row--${kind} strong`)).toHaveText("retained content");
      if (kind === "link") await expect(first).toHaveText("previous paragraph");
      if (kind === "link") await expect(page.locator(".block-link-controls a")).toHaveAttribute("href", /^https:\/\/example\.com\/?$/);
    });
  }

  test("formatting the focused table cell redraws immediately and survives reload", async ({ page }) => {
    await openDocument(page, fixture.artifactId);
    const cell = await insertTable(page);
    await cell.click();
    await page.keyboard.type("visible bold");
    await cell.press("Home");
    await cell.press("Shift+End");
    await page.getByRole("toolbar", { name: "单元格工具栏", exact: true }).getByRole("button", { name: "加粗", exact: true }).click();
    await expect(cell.locator("strong")).toHaveText("visible bold");
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    await page.reload();
    await expect(page.locator(".block-table__cell strong").first()).toHaveText("visible bold");
  });

  test("context cut copies rich text before deleting and supports undo", async ({ page, context, request }) => {
    await context.grantPermissions(["clipboard-read", "clipboard-write"]);
    await openDocument(page, fixture.artifactId);
    const editor = page.locator(".block-row__content").first();
    await editor.click();
    await page.keyboard.type("cut me");
    await editor.press("Home");
    await editor.press("Shift+End");
    await page.keyboard.press("ControlOrMeta+b");
    await expect(editor.locator("strong")).toHaveText("cut me");
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    await editor.click({ button: "right" });
    await page.getByRole("menuitem", { name: "剪切", exact: true }).click();
    await expect(editor).toBeEmpty();
    expect(await page.evaluate(() => navigator.clipboard.readText())).toBe("cut me");
    const html = await page.evaluate(async () => {
      const item = (await navigator.clipboard.read())[0];
      return (await item.getType("text/html")).text();
    });
    expect(html).toContain("<strong>");
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    await page.keyboard.press("ControlOrMeta+z");
    await expect(editor).toHaveText("cut me");
    await waitForPersistedText(request, fixture.artifactId, "cut me");
    await page.reload();
    await expect(editor.locator("strong")).toHaveText("cut me");
  });

  test("denied clipboard writes preserve selected body text", async ({ page }) => {
    await openDocument(page, fixture.artifactId);
    const editor = page.locator(".block-row__content").first();
    await editor.click();
    await page.keyboard.type("keep me");
    await editor.press("Home");
    await editor.press("Shift+End");
    await denyClipboard(page);
    await editor.click({ button: "right" });
    await page.getByRole("menuitem", { name: "剪切", exact: true }).click();
    await expect(page.getByRole("alert")).toContainText("原文已保留");
    await expect(editor).toHaveText("keep me");
  });

  test("table cut clears cells only after copying and never deletes rows", async ({ page, context }) => {
    await context.grantPermissions(["clipboard-read", "clipboard-write"]);
    await openDocument(page, fixture.artifactId);
    const cell = await insertTable(page);
    await cell.click();
    await page.keyboard.type("cell payload");
    await page.getByRole("button", { name: "选择第 1 行", exact: true }).click({ button: "right" });
    await page.getByRole("menuitem", { name: "剪切", exact: true }).click();
    await expect(cell).toBeEmpty();
    await expect(page.locator(".block-table__cell")).toHaveCount(4);
    expect(await page.evaluate(() => navigator.clipboard.readText())).toContain("cell payload");
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    await page.keyboard.press("Escape");
    await cell.click();
    await page.keyboard.press("ControlOrMeta+z");
    await expect(cell).toHaveText("cell payload");
    await denyClipboard(page);
    await page.getByRole("button", { name: "选择第 1 行", exact: true }).click({ button: "right" });
    await page.getByRole("menuitem", { name: "剪切", exact: true }).click();
    await expect(page.getByRole("alert")).toContainText("原内容已保留");
    await expect(cell).toHaveText("cell payload");
    await expect(page.locator(".block-table__cell")).toHaveCount(4);
  });
});

async function insertTable(page: Page) {
  await blockMenuTrigger(page, "插入块").click();
  await page.getByLabel("插入表格").click();
  await page.getByRole("gridcell", { name: "2行2列表格" }).click();
  return page.getByRole("table", { name: "表格块" }).locator("td").first();
}

async function denyClipboard(page: Page) {
  await page.evaluate(() => {
    Object.defineProperty(navigator, "clipboard", { configurable: true, value: {
      write: async () => { throw new DOMException("denied", "NotAllowedError"); },
      writeText: async () => { throw new DOMException("denied", "NotAllowedError"); },
    } });
  });
}
