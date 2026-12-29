import { checkedControl } from "../support/toolbarChecks.js";
import { expect, test, type APIRequestContext, type Page } from "@playwright/test";
import type { SnapshotEnvelope } from "@open-office/schema/artifact";

import { createDocumentFixture, deleteFixture, openDocument } from "../support/fixtures.js";
import { blockMenuTrigger } from "../support/selectors.js";

const testImage = Buffer.from(
  '<svg xmlns="http://www.w3.org/2000/svg" width="160" height="100"><rect width="160" height="100" fill="#2684ff"/></svg>',
);

async function loadImage(page: Page, id: string) {
  await openDocument(page, id);
  await blockMenuTrigger(page, "插入块").click();
  const menu = page.getByRole("menu", { name: "块菜单" });
  await menu.getByRole("menuitem", { name: "图片", exact: true }).click();
  await menu.getByLabel("在此处上传图片", { exact: true }).setInputFiles({
    name: "panel-image.svg", mimeType: "image/svg+xml", buffer: testImage,
  });
  await expect(page.locator(".block-image img")).toBeVisible();
  await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
  await page.locator(".block-image").click();
}

async function snapshot(request: APIRequestContext, id: string) {
  const response = await request.get(`http://127.0.0.1:8788/api/artifacts/${id}/snapshot`);
  expect(response.ok()).toBeTruthy();
  return await response.json() as SnapshotEnvelope;
}

function imageText(value: SnapshotEnvelope, field: "caption" | "alt") {
  if (value.artifact.payload.kind !== "document") throw new Error("Expected a document");
  const block = value.artifact.payload.data.blocks.find((candidate) => candidate.data.type === "image");
  if (block?.data.type !== "image") throw new Error("Expected an image");
  return block.data.data[field];
}

for (const { field, label } of [
  { field: "caption", label: "图片题注" },
  { field: "alt", label: "图片替代文本" },
] as const) {
  test(`${field} keyboard submit and cancel restore image navigation without committing a cancelled draft`, async ({ page, request }) => {
    const fixture = await createDocumentFixture(request, `E2E image ${field} focus`);
    try {
      await loadImage(page, fixture.artifactId);
      const before = await snapshot(request, fixture.artifactId);
      const image = page.locator(".block-image");
      const dialog = page.getByRole("dialog", { name: label, exact: true });
      const input = dialog.getByRole("textbox");
      await page.getByRole("button", { name: label, exact: true }).click();
      await input.fill("");
      await input.pressSequentially("saved image text");
      await expect(input).toHaveValue("saved image text");
      await input.press("Enter");
      await expect(dialog).toHaveCount(0);
      await expect(image).toBeFocused();
      await expect.poll(async () => imageText(await snapshot(request, fixture.artifactId), field)).toBe("saved image text");
      const committed = await snapshot(request, fixture.artifactId);
      expect(committed.artifact.revision).toBe(before.artifact.revision + 1);

      await page.getByRole("button", { name: label, exact: true }).click();
      await input.fill("discard this draft");
      await input.press("Escape");
      await expect(dialog).toHaveCount(0);
      await expect(image).toBeFocused();
      expect((await snapshot(request, fixture.artifactId)).artifact).toEqual(committed.artifact);
      await page.keyboard.press("ArrowRight");
      await expect(page.locator("[data-block-id]")).toHaveCount(2);
      await expect(page.locator('[contenteditable="true"]')).toBeFocused();
      await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
      await page.reload();
      await expect(image).toBeVisible();
      expect(imageText(await snapshot(request, fixture.artifactId), field)).toBe("saved image text");
      checkedControl("文档", "图片选中浮栏", label);
      checkedControl("文档", "图片选中浮栏 · " + label, label.slice(2));
    } finally { await deleteFixture(request, fixture); }
  });

  test(`${field} composition keys keep the panel open and outside clicks keep their focus`, async ({ page, request }) => {
    const fixture = await createDocumentFixture(request, `E2E image ${field} composition`);
    try {
      await loadImage(page, fixture.artifactId);
      await page.keyboard.press("ArrowRight");
      const paragraph = page.locator('[contenteditable="true"]');
      await expect(paragraph).toBeFocused();
      await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
      const before = await snapshot(request, fixture.artifactId);
      await page.locator(".block-image").click();
      await page.getByRole("button", { name: label, exact: true }).click();
      const dialog = page.getByRole("dialog", { name: label, exact: true });
      const input = dialog.getByRole("textbox");
      await input.fill("composition draft");
      // Exercise both modern composition state and the legacy IME key code.
      for (const key of ["Enter", "Escape"]) {
        for (const flags of [{ isComposing: true, keyCode: 0 }, { isComposing: false, keyCode: 229 }]) {
          const prevented = await input.evaluate((element, init) => {
            const event = new KeyboardEvent("keydown", { ...init, bubbles: true, cancelable: true });
            element.dispatchEvent(event);
            return event.defaultPrevented;
          }, { key, ...flags });
          expect(prevented).toBe(false);
          await expect(dialog).toBeVisible();
          await expect(input).toBeFocused();
          await expect(input).toHaveValue("composition draft");
        }
      }
      expect((await snapshot(request, fixture.artifactId)).artifact).toEqual(before.artifact);
      await paragraph.click();
      await expect(dialog).toHaveCount(0);
      await expect(paragraph).toBeFocused();
      expect((await snapshot(request, fixture.artifactId)).artifact).toEqual(before.artifact);
    } finally { await deleteFixture(request, fixture); }
  });
}
