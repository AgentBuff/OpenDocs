import { expect, test } from "@playwright/test";
import { createDocumentFixture, deleteFixture, openDocument, waitForPersistedText, readDocumentText, type DocumentFixture } from "../support/fixtures.js";

test.describe("Document canonical offline recovery", () => {
  let fixture: DocumentFixture;
  test.beforeEach(async ({ request }) => { fixture = await createDocumentFixture(request, "E2E offline document"); });
  test.afterEach(async ({ request }) => { await deleteFixture(request, fixture); });
  test("loads a clean cached document offline and retains edits across reload and closed-tab recovery", async ({ page, context, request }) => {
    page.on("dialog", dialog => void dialog.accept());
    await openDocument(page, fixture.artifactId); const paragraph = page.locator(".block-row__content").first();
    await paragraph.fill("ONLINE_BASE"); await waitForPersistedText(request, fixture.artifactId, "ONLINE_BASE");
    await expect(page.locator("html")).toHaveAttribute("data-offline-shell", "ready");
    await context.setOffline(true); await page.reload(); await expect(paragraph).toContainText("ONLINE_BASE");
    await paragraph.fill("OFFLINE_RECOVERED"); await page.reload(); await expect(paragraph).toContainText("OFFLINE_RECOVERED");
    await page.close(); const reopened = await context.newPage(); await openDocument(reopened, fixture.artifactId);
    await expect(reopened.locator(".block-row__content").first()).toContainText("OFFLINE_RECOVERED");
    expect(await readDocumentText(request, fixture.artifactId)).toContain("ONLINE_BASE");
    await context.setOffline(false); await waitForPersistedText(request, fixture.artifactId, "OFFLINE_RECOVERED");
    await expect(reopened.locator(".editor__status")).toHaveText("所有更改已保存");
  });
  test("persists an offline undo/redo branch through refresh", async ({ page, context, request }) => {
    page.on("dialog", dialog => void dialog.accept()); await openDocument(page, fixture.artifactId);
    const paragraph = page.locator(".block-row__content").first(); await paragraph.fill("BASE_FOR_UNDO");
    await waitForPersistedText(request, fixture.artifactId, "BASE_FOR_UNDO");
    await expect(page.locator("html")).toHaveAttribute("data-offline-shell", "ready");
    await context.setOffline(true); await paragraph.fill("LOCAL_UNDO_BRANCH"); await paragraph.press("ControlOrMeta+z");
    await expect(paragraph).toContainText("BASE_FOR_UNDO"); await page.reload(); await paragraph.press("ControlOrMeta+Shift+z");
    await expect(paragraph).toContainText("LOCAL_UNDO_BRANCH");
    await context.setOffline(false); await waitForPersistedText(request, fixture.artifactId, "LOCAL_UNDO_BRANCH");
  });
});
