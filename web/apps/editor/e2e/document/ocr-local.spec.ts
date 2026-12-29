import { checkedControl } from "../support/toolbarChecks.js";
import { expect, test, type APIRequestContext, type Page } from "@playwright/test";
import type { SnapshotEnvelope } from "@open-office/schema/artifact";
import { createDocumentFixture, deleteFixture, openDocument } from "../support/fixtures.js";
import { blockMenuTrigger } from "../support/selectors.js";
async function snapshot(request: APIRequestContext, id: string) { return await (await request.get(`http://127.0.0.1:8788/api/artifacts/${id}/snapshot`)).json() as SnapshotEnvelope; }
async function image(page: Page, id: string, text: string) {
  await page.addInitScript(() => Object.defineProperty(window, "TextDetector", { configurable: true, value: undefined }));
  await openDocument(page, id);
  const encoded = await page.evaluate(async text => {
    await new Promise<void>((resolve, reject) => { const css = document.createElement("link"); css.rel = "stylesheet"; css.href = "/fonts/noto-sans-sc/font.css"; css.onload = () => resolve(); css.onerror = () => reject(new Error("font missing")); document.head.append(css); });
    await document.fonts.load('72px "Noto Sans SC"', text);
    const canvas = document.createElement("canvas"); canvas.width = 1400; canvas.height = 220;
    const context = canvas.getContext("2d")!; context.fillStyle = "white"; context.fillRect(0, 0, canvas.width, canvas.height); context.font = '72px "Noto Sans SC", sans-serif'; context.fillStyle = "black"; context.fillText(text, 70, 140);
    return canvas.toDataURL("image/png").split(",")[1];
  }, text);
  await blockMenuTrigger(page, "插入块").click(); const menu = page.getByRole("menu", { name: "块菜单" });
  await menu.getByRole("menuitem", { name: "图片", exact: true }).click();
  await menu.getByLabel("在此处上传图片", { exact: true }).setInputFiles({ name: "ocr-real.png", mimeType: "image/png", buffer: Buffer.from(encoded, "base64") });
  await expect(page.locator(".block-image img")).toBeVisible(); await expect(page.locator(".editor__status")).toHaveText("所有更改已保存"); await page.locator(".block-image").click();
}
for (const text of ["OPEN OFFICE 2026", "中文识别测试", "中文识别测试 OPEN OFFICE 2026", "OPEN OFFICE 2026 中文识别测试"]) {
  test(`real local OCR recognizes ${text} with same-origin model assets`, async ({ page, request, context }) => {
    test.setTimeout(90000); const fixture = await createDocumentFixture(request, `E2E real OCR ${text}`);
    const external: string[] = []; const modelRequests: string[] = [];
    context.on("request", request => { const url = request.url(); if (/^https?:/.test(url) && !/^http:\/\/(127\.0\.0\.1|localhost):/.test(url)) external.push(url); if (url.includes("/ocr/v7/")) modelRequests.push(url); });
    try {
      await image(page, fixture.artifactId, text); const before = await snapshot(request, fixture.artifactId);
      await page.getByRole("button", { name: "提取图片文字", exact: true }).click();
      await expect.poll(async () => { const state = await snapshot(request, fixture.artifactId); return state.artifact.payload.kind === "document" ? state.artifact.payload.data.blocks.map(block => block.content?.text ?? "").join("").replace(/\s/g, "") : ""; }, { timeout: 60000 }).toContain(text.replace(/\s/g, ""));
      const after = await snapshot(request, fixture.artifactId); expect(after.artifact.revision).toBe(before.artifact.revision + 1);
      expect(external).toEqual([]); expect(modelRequests.some(url => url.endsWith("worker.min.js"))).toBe(true);
      expect(modelRequests.some(url => /\/core\/tesseract-core(?:-simd|-relaxedsimd)?\.wasm\.js$/.test(url))).toBe(true);
      await expect(page.locator(".block-image img")).toBeVisible(); await page.getByRole("button", { name: "撤销", exact: true }).click();
      await expect.poll(async () => (await snapshot(request, fixture.artifactId)).artifact.payload).toEqual(before.artifact.payload);
      checkedControl("文档", "图片选中浮栏", "提取图片文字");
    } finally { await deleteFixture(request, fixture); }
  });
}
test("local OCR resource failure and cancellation preserve the image snapshot", async ({ page, request, context }) => {
  const fixture = await createDocumentFixture(request, "E2E local OCR failure");
  try {
    await image(page, fixture.artifactId, "CANCEL OCR"); const before = await snapshot(request, fixture.artifactId);
    // Keep one route across both attempts. Reconfiguring interception while
    // Chromium destroys the failed nested worker can leave unroute pending.
    let fail = true, failedRequests = 0, blockedRequests = 0;
    await context.route("**/ocr/v7/worker.min.js", async route => {
      if (fail) {
        failedRequests += 1;
        await route.fulfill({ status: 503, body: "unavailable" });
      } else {
        // A loaded worker that never replies leaves recognition pending until cancellation.
        await route.fulfill({ contentType: "application/javascript", body: "self.onmessage = () => {};" });
        blockedRequests += 1;
      }
    });
    await page.getByRole("button", { name: "提取图片文字", exact: true }).click();
    await expect.poll(() => failedRequests).toBeGreaterThan(0);
    await expect(page.getByRole("alert")).toContainText("本地文字识别失败");
    expect((await snapshot(request, fixture.artifactId)).artifact).toEqual(before.artifact);
    fail = false;
    await page.getByRole("button", { name: "提取图片文字", exact: true }).click();
    await expect.poll(() => blockedRequests).toBeGreaterThan(0);
    await page.getByRole("button", { name: "取消识别", exact: true }).click();
    await expect(page.getByRole("button", { name: "提取图片文字", exact: true })).toBeEnabled();
    expect((await snapshot(request, fixture.artifactId)).artifact).toEqual(before.artifact);
    await expect(page.locator(".block-image img")).toBeVisible();
  } finally { await deleteFixture(request, fixture); }
});
