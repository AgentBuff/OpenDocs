import { readFile } from "node:fs/promises";
import { expect, test } from "@playwright/test";
import { createDocumentFixture, deleteFixture, openDocument, readDocumentText } from "../support/fixtures.js";

test("DOCX export waits for the pending transaction and contains the last typed text", async ({ page, request }) => {
  const fixture = await createDocumentFixture(request, "E2E export barrier");
  let importedId: string | null = null;
  let release!: () => void;
  const gate = new Promise<void>((resolve) => { release = resolve; });
  let transactionWaiting = false;
  let exportRequests = 0;
  try {
    await openDocument(page, fixture.artifactId);
    await page.getByRole("button", { name: "工具栏切换" }).click();
    await page.getByRole("menuitem", { name: "简约工具栏" }).click();
    await page.route(`**/api/artifacts/${fixture.artifactId}/transactions`, async (route) => {
      transactionWaiting = true;
      await gate;
      await route.continue();
    });
    await page.route(`**/api/artifacts/${fixture.artifactId}/export/docx`, async (route) => {
      exportRequests += 1;
      await route.continue();
    });
    await page.locator(".block-row__content").first().fill("last edit belongs in exported document");
    const pendingDownload = page.waitForEvent("download");
    const exportButton = page.getByRole("button", { name: "导出 DOCX", exact: true });
    await exportButton.click();
    await expect.poll(() => transactionWaiting).toBe(true);
    await expect(exportButton).toBeDisabled();
    expect(exportRequests).toBe(0);
    release();
    const download = await pendingDownload;
    const path = await download.path();
    expect(path).not.toBeNull();
    const imported = await request.post("http://127.0.0.1:8788/api/artifacts/import", {
      multipart: { file: { name: "export-check.docx", mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document", buffer: await readFile(path!) } },
    });
    expect(imported.ok(), await imported.text()).toBeTruthy();
    importedId = (await imported.json() as { id: string }).id;
    expect(await readDocumentText(request, importedId)).toContain("last edit belongs in exported document");
    expect(exportRequests).toBe(1);
    await expect(exportButton).toBeEnabled();
  } finally {
    release();
    await deleteFixture(request, fixture);
    if (importedId) await request.delete(`http://127.0.0.1:8788/api/artifacts/${importedId}`);
  }
});

test("a failed save blocks DOCX export and keeps the local draft", async ({ page, request }) => {
  const fixture = await createDocumentFixture(request, "E2E failed export barrier");
  let exported = false;
  try {
    await openDocument(page, fixture.artifactId);
    await page.getByRole("button", { name: "工具栏切换" }).click();
    await page.getByRole("menuitem", { name: "简约工具栏" }).click();
    await page.route(`**/api/artifacts/${fixture.artifactId}/transactions`, (route) => route.fulfill({ status: 400, contentType: "application/json", body: JSON.stringify({ error: "rejected fixture transaction" }) }));
    await page.route(`**/api/artifacts/${fixture.artifactId}/export/docx`, (route) => { exported = true; return route.abort(); });
    await page.locator(".block-row__content").first().fill("preserve this draft");
    await page.getByRole("button", { name: "导出 DOCX", exact: true }).click();
    await expect(page.getByRole("button", { name: "导出 DOCX", exact: true })).toBeEnabled();
    await expect(page.getByText(/保存失败/).first()).toBeVisible();
    expect(exported).toBe(false);
    await expect(page.locator(".block-row__content").first()).toHaveText("preserve this draft");
  } finally { await deleteFixture(request, fixture); }
});
