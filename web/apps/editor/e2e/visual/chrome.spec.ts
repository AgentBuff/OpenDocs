import { expect, test } from "@playwright/test";

import {
  createDocumentFixture,
  deleteFixture,
  openDocument,
  type DocumentFixture,
} from "../support/fixtures.js";
import { blockMenu, blockMenuTrigger } from "../support/selectors.js";

test.describe("Document chrome visual baselines", () => {
  // These reference images were captured at the 1280 × 720 desktop breakpoint.
  test.use({ viewport: { width: 1280, height: 720 } });
  let fixture: DocumentFixture;

  test.beforeEach(async ({ request }) => {
    fixture = await createDocumentFixture(request, "Visual chrome document");
  });

  test.afterEach(async ({ request }) => {
    await deleteFixture(request, fixture);
  });

  test("keeps the top toolbar readable in light and dark themes", async ({ page }) => {
    await openDocument(page, fixture.artifactId);
    const toolbar = page.getByRole("tabpanel", { name: "开始", exact: true });
    await expect(toolbar.getByRole("group", { name: "字体与文本格式" })).toBeVisible();
    await expect(toolbar.getByRole("button", { name: "加粗", exact: true })).toBeVisible();
    await expect(toolbar).toHaveScreenshot("document-toolbar-light.png");

    await page.getByRole("button", { name: "选择配色（当前为纯净白）" }).click();
    await page.getByRole("menuitemradio", { name: "深邃黑" }).click();
    await expect(toolbar).toHaveScreenshot("document-toolbar-dark.png");
  });

  test("keeps the floating block menu legible in dark theme", async ({ page }) => {
    await openDocument(page, fixture.artifactId);
    await page.getByRole("button", { name: "选择配色（当前为纯净白）" }).click();
    await page.getByRole("menuitemradio", { name: "深邃黑" }).click();
    await blockMenuTrigger(page, "插入块").click();
    const menu = blockMenu(page);
    await expect(menu.getByRole("menuitem", { name: "链接块", exact: true })).toBeVisible();
    // New body paragraphs use justified alignment in both the ribbon and the block menu.
    await expect(menu.getByRole("menuitemradio", { name: "两端对齐" })).toBeChecked();
    await expect(menu).toHaveScreenshot("block-menu-dark.png");
  });
});
