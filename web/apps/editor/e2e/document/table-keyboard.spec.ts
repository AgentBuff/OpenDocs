import { expect, test, type Page } from "@playwright/test";
import { createDocumentFixture, deleteFixture, openDocument, type DocumentFixture } from "../support/fixtures.js";
import { blockMenuTrigger } from "../support/selectors.js";

test.describe("Document table keyboard and clipboard", () => {
  let fixture: DocumentFixture;
  test.beforeEach(async ({ request }) => { fixture = await createDocumentFixture(request, "E2E parity table keyboard"); });
  test.afterEach(async ({ request }) => { await deleteFixture(request, fixture); });

  test("Shift+Arrow selects cell text while Tab navigates and grows the last row", async ({ page }) => {
    await openDocument(page, fixture.artifactId); await insertTable(page);
    const cells = page.locator(".block-table__cell");
    await cells.first().click(); await page.keyboard.type("abcdef");
    await page.keyboard.press("Shift+ArrowLeft");
    expect(await page.evaluate(() => window.getSelection()?.toString())).toBe("f");
    await expect(page.locator(".block-table__cell--selected")).toHaveCount(0);
    await page.keyboard.press("Tab"); await expect(cells.nth(1)).toBeFocused();
    await page.keyboard.press("Shift+Tab"); await expect(cells.first()).toBeFocused();
    await cells.last().click(); await page.keyboard.type("last");
    await page.keyboard.press("Tab");
    await expect(cells).toHaveCount(6); await expect(cells.nth(4)).toBeFocused();
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    await page.keyboard.press("ControlOrMeta+z");
    await expect(cells).toHaveCount(4); await expect(cells.last()).toHaveText("last");
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    await page.reload(); await expect(cells).toHaveCount(4); await expect(cells.last()).toHaveText("last");
  });

  test("TSV paste expands a grid atomically, preserves strings and survives reload", async ({ page, context }) => {
    await context.grantPermissions(["clipboard-read", "clipboard-write"]);
    await openDocument(page, fixture.artifactId); await insertTable(page);
    const cells = page.locator(".block-table__cell");
    await cells.last().click();
    await page.evaluate(() => navigator.clipboard.writeText("001\t=SUM(A1)\nTRUE\t🙂"));
    await page.keyboard.press("ControlOrMeta+v");
    await expect(cells).toHaveCount(9);
    await expect(cells).toHaveText(["", "", "", "", "001", "=SUM(A1)", "", "TRUE", "🙂"]);
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    await page.keyboard.press("ControlOrMeta+z"); await expect(cells).toHaveCount(4);
    await expect(page.getByRole("button", { name: "重做", exact: true })).toBeEnabled();
    await page.keyboard.press("ControlOrMeta+Shift+z"); await expect(cells).toHaveCount(9);
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    await page.reload(); await expect(cells).toHaveText(["", "", "", "", "001", "=SUM(A1)", "", "TRUE", "🙂"]);
  });

  test("grid Delete and typing replace selected cells, and undo restores the whole selection", async ({ page, context }) => {
    await context.grantPermissions(["clipboard-read", "clipboard-write"]);
    await openDocument(page, fixture.artifactId); await insertTable(page);
    const cells = page.locator(".block-table__cell");
    await cells.first().click();
    await page.evaluate(() => navigator.clipboard.writeText("A\tB\nC\tD")); await page.keyboard.press("ControlOrMeta+v");
    await expect(cells).toHaveText(["A", "B", "C", "D"]);
    await page.getByRole("button", { name: "选择第 1 行", exact: true }).click();
    await page.keyboard.press("Delete"); await expect(cells).toHaveText(["", "", "C", "D"]);
    await page.keyboard.press("ControlOrMeta+z"); await expect(cells).toHaveText(["A", "B", "C", "D"]);
    await page.getByRole("button", { name: "选择第 1 行", exact: true }).click();
    await page.keyboard.type("X"); await expect(cells).toHaveText(["X", "", "C", "D"]);
    await page.keyboard.press("ControlOrMeta+z"); await expect(cells).toHaveText(["A", "B", "C", "D"]);
  });

  test("keyboard cut copies the selected grid before clearing its cells", async ({ page, context }) => {
    await context.grantPermissions(["clipboard-read", "clipboard-write"]);
    await openDocument(page, fixture.artifactId); await insertTable(page);
    const cells = page.locator(".block-table__cell");
    await cells.first().click();
    await page.evaluate(() => navigator.clipboard.writeText("A\tB\nC\tD")); await page.keyboard.press("ControlOrMeta+v");
    await expect(cells).toHaveText(["A", "B", "C", "D"]);
    await page.getByRole("button", { name: "选择第 1 行", exact: true }).click();
    await page.keyboard.press("ControlOrMeta+x");
    await expect(cells).toHaveText(["", "", "C", "D"]);
    expect(await page.evaluate(() => navigator.clipboard.readText())).toBe("A\tB");
    await page.keyboard.press("ControlOrMeta+z"); await expect(cells).toHaveText(["A", "B", "C", "D"]);
  });

  test("unsupported clipboard payloads leave the selected grid unchanged", async ({ page, context }) => {
    await context.grantPermissions(["clipboard-read", "clipboard-write"]);
    await openDocument(page, fixture.artifactId); await insertTable(page);
    const cells = page.locator(".block-table__cell");
    await cells.first().click();
    await page.evaluate(() => navigator.clipboard.writeText("A\tB\nC\tD"));
    await page.keyboard.press("ControlOrMeta+v");
    await expect(cells).toHaveText(["A", "B", "C", "D"]);
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    for (const kind of ["image", "html"] as const) {
      await page.getByRole("button", { name: "选择第 1 行", exact: true }).click();
      await page.evaluate((payload) => {
        const clipboardData = new DataTransfer();
        if (payload === "image") clipboardData.items.add(new File(["test-image"], "test.png", { type: "image/png" }));
        else clipboardData.setData("text/html", "<p>HTML only</p>");
        document.activeElement?.dispatchEvent(new ClipboardEvent("paste", { clipboardData, bubbles: true, cancelable: true }));
      }, kind);
      await expect(page.getByRole("alert")).toContainText("原内容已保留");
      await expect(cells).toHaveText(["A", "B", "C", "D"]);
    }
    await page.reload(); await expect(cells).toHaveText(["A", "B", "C", "D"]);
  });
});

async function insertTable(page: Page) {
  await blockMenuTrigger(page, "插入块").click();
  await page.getByLabel("插入表格").click();
  await page.getByRole("gridcell", { name: "2行2列表格" }).click();
}
