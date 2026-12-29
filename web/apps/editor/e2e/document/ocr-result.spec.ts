import { expect, test, type APIRequestContext, type Page } from "@playwright/test";
import type { SnapshotEnvelope } from "@open-office/schema/artifact";
import { createDocumentFixture, deleteFixture, openDocument } from "../support/fixtures.js";
import { blockMenuTrigger } from "../support/selectors.js";

// Synthetic image and a controlled detector validate the editor's result and
// failure lifecycle; they do not claim an OCR provider exists in Chromium.
const testImage = Buffer.from("iVBORw0KGgoAAAANSUhEUgAAAHgAAAA8CAIAAAAiz+n/AAAAhklEQVR4nO3QAQkAIADAMOMY0bCGsYXCHTzA2Zhr60Lj+cEngQbdCjToVqBBtwINuhVo0K1Ag24FGnQr0KBbgQbdCjToVqBBtwINuhVo0K1Ag24FGnQr0KBbgQbdCjToVqBBtwINuhVo0K1Ag24FGnQr0KBbgQbdCjToVqBBtwINuhVo0K0OaBXB6OCZ1igAAAAASUVORK5CYII=", "base64");
const recognized = "识别结果第一行\nsecond line";

async function loadImage(page: Page, id: string) {
  await openDocument(page, id);
  await blockMenuTrigger(page, "插入块").click();
  const menu = page.getByRole("menu", { name: "块菜单" });
  await menu.getByRole("menuitem", { name: "图片", exact: true }).click();
  await menu.getByLabel("在此处上传图片", { exact: true }).setInputFiles({ name: "ocr-test.png", mimeType: "image/png", buffer: testImage });
  await expect(page.locator(".block-image img")).toBeVisible();
  await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
  await page.locator(".block-image").click();
}

async function snapshot(request: APIRequestContext, id: string) {
  const response = await request.get(`http://127.0.0.1:8788/api/artifacts/${id}/snapshot`);
  expect(response.ok()).toBeTruthy();
  return await response.json() as SnapshotEnvelope;
}

async function installDetector(page: Page, deferred = false) {
  await page.addInitScript(({ deferred, recognized }) => {
    const control = window as typeof window & { TextDetector?: unknown; finishOcr?: () => void; ocrStarted?: boolean };
    control.TextDetector = class {
      detect() {
        control.ocrStarted = true;
        const results = recognized.split("\n").map(rawValue => ({ rawValue }));
        return deferred ? new Promise(resolve => { control.finishOcr = () => resolve(results); }) : Promise.resolve(results);
      }
    };
  }, { deferred, recognized });
}

test("OCR remains available through the local engine when the native detector is absent", async ({ page, request }) => {
  const fixture = await createDocumentFixture(request, "E2E OCR capability");
  try {
    await page.addInitScript(() => { Object.defineProperty(window, "TextDetector", { value: undefined, configurable: true }); });
    await loadImage(page, fixture.artifactId);
    const button = page.getByRole("button", { name: "提取图片文字", exact: true });
    await expect(button).toBeEnabled();
    await expect(button).toHaveAttribute("title", "本地提取中英文文字，图片不会上传");
  } finally { await deleteFixture(request, fixture); }
});

test("a detector result is one saved insertion with one undo and redo", async ({ page, request }) => {
  const fixture = await createDocumentFixture(request, "E2E OCR atomic result");
  try {
    await installDetector(page);
    await loadImage(page, fixture.artifactId);
    const before = await snapshot(request, fixture.artifactId);
    await page.getByRole("button", { name: "提取图片文字", exact: true }).click();
    await expect(page.locator(".block-row__content")).toHaveText(recognized, { useInnerText: true });
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    const after = await snapshot(request, fixture.artifactId);
    expect(after.artifact.revision).toBe(before.artifact.revision + 1);
    expect(after.artifact.payload.kind).toBe("document");
    if (after.artifact.payload.kind !== "document") throw new Error("not a document");
    expect(after.artifact.payload.data.blocks.at(-1)?.content?.text).toBe(recognized);
    await page.getByRole("button", { name: "撤销", exact: true }).click();
    await expect.poll(async () => (await snapshot(request, fixture.artifactId)).artifact.payload).toEqual(before.artifact.payload);
    await expect(page.locator(".block-row__content")).toHaveCount(0);
    await expect(page.getByRole("button", { name: "重做", exact: true })).toBeEnabled();
    await page.getByRole("button", { name: "重做", exact: true }).click();
    await expect.poll(async () => (await snapshot(request, fixture.artifactId)).artifact.payload).toEqual(after.artifact.payload);
    await page.reload();
    await expect(page.locator(".block-row__content")).toHaveText(recognized, { useInnerText: true });
    await expect(page.locator(".block-image img")).toBeVisible();
  } finally { await deleteFixture(request, fixture); }
});

for (const operation of ["change", "delete"] as const) {
  test(`a pending detector result is rejected after its image ${operation}`, async ({ page, request }) => {
    const fixture = await createDocumentFixture(request, `E2E OCR stale ${operation}`);
    try {
      await installDetector(page, true);
      await loadImage(page, fixture.artifactId);
      if (operation === "delete") {
        await page.keyboard.press("ArrowRight");
        await expect(page.locator(".block-row__content")).toHaveCount(1);
        await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
        await page.locator(".block-image").click();
      }
      await page.getByRole("button", { name: "提取图片文字", exact: true }).click();
      await expect.poll(() => page.evaluate(() => (window as typeof window & { ocrStarted?: boolean }).ocrStarted)).toBe(true);
      if (operation === "change") {
        await page.getByRole("button", { name: "图片替代文本", exact: true }).click();
        const input = page.getByRole("dialog", { name: "图片替代文本" }).getByRole("textbox");
        await input.fill("updated source"); await input.press("Enter");
        await expect(page.locator(".block-image img")).toHaveAttribute("alt", "updated source");
      } else {
        await page.getByRole("button", { name: "删除图片", exact: true }).click();
        await expect(page.locator(".block-image")).toHaveCount(0);
      }
      await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
      const changed = await snapshot(request, fixture.artifactId);
      await page.evaluate(() => (window as typeof window & { finishOcr?: () => void }).finishOcr?.());
      if (operation === "change") await expect(page.getByRole("alert")).toContainText("未插入过期结果");
      expect((await snapshot(request, fixture.artifactId)).artifact).toEqual(changed.artifact);
      await expect(page.getByText("识别结果第一行", { exact: true })).toHaveCount(0);
    } finally { await deleteFixture(request, fixture); }
  });
}
