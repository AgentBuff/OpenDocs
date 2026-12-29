import { expect, test, type APIRequestContext } from "@playwright/test";
import { delayChineseFont } from "../support/fontLoading.js";

import {
  createDocumentFixture,
  deleteFixture,
  openDocument,
  waitForPersistedText,
  type DocumentFixture,
} from "../support/fixtures.js";

const EDITOR = '[contenteditable="true"]';
const FONT_STACK = '"Noto Sans SC", sans-serif';

async function snapshotFontFamilies(request: APIRequestContext, artifactId: string): Promise<string[]> {
  const response = await request.get(`http://127.0.0.1:8788/api/artifacts/${artifactId}/snapshot`);
  const payload = (await response.json()) as {
    artifact: { payload: { data: { blocks?: Array<{ content?: { runs?: Array<{ style?: { fontFamily?: string | null } }> } | null }> } } };
  };
  return (payload.artifact.payload.data.blocks ?? []).flatMap(
    (block) => (block.content?.runs ?? []).flatMap((run) => (run.style?.fontFamily ? [run.style.fontFamily] : [])),
  );
}

test.describe("Document font persistence", () => {
  let fixture: DocumentFixture;

  test.beforeEach(async ({ request }) => {
    fixture = await createDocumentFixture(request, "E2E font document");
  });

  test.afterEach(async ({ request }) => {
    await deleteFixture(request, fixture);
  });

  test("applying a Chinese font from the toolbar persists and survives reload", async ({ page, request }) => {
    await openDocument(page, fixture.artifactId);
    const editor = page.locator(EDITOR).first();
    await editor.click();
    await page.keyboard.type("思源黑体测试");
    await waitForPersistedText(request, fixture.artifactId, "思源黑体测试");

    const font = await delayChineseFont(page);
    try {
      // Select the text, open the font combobox, pick 思源黑体.
      await page.keyboard.press("ControlOrMeta+a");
      const trigger = page.locator('[aria-label="字体"]').first();
      await expect(trigger).toBeEnabled();
      await trigger.click();
      await page.locator('[role="option"]', { hasText: "思源黑体" }).first().click();
      await font.started;
      await expect(page.getByRole("listbox", { name: "字体", exact: true })).toHaveAttribute("aria-busy", "true");
      await page.keyboard.press("Escape");
      font.release();

      // The simulated network delay ends before the font is actually loaded.
      // Start the persistence deadline only once the original selection is styled.
      await expect(editor.locator('span[style*="font-family"]')).toHaveText("思源黑体测试", { timeout: 30_000 });
      await expect(trigger).toContainText("思源黑体");
      // The chosen stack is persisted verbatim (not a token).
      await expect
        .poll(async () => snapshotFontFamilies(request, fixture.artifactId), { timeout: 12_000 })
        .toContain(FONT_STACK);

      // The full stack survives reload, confirming the round-trip constraint.
      await page.reload();
      const afterReload = await snapshotFontFamilies(request, fixture.artifactId);
      expect(afterReload.filter((name) => name === FONT_STACK).length).toBeGreaterThanOrEqual(1);
    } finally { font.release(); }
  });

  test("font search preserves the full-document target until delayed font loading completes", async ({ page, request }) => {
    await openDocument(page, fixture.artifactId);
    const editor = page.locator(EDITOR).first();
    await editor.click(); await page.keyboard.type("search target");
    await waitForPersistedText(request, fixture.artifactId, "search target");
    const font = await delayChineseFont(page);
    try {
      await page.keyboard.press("ControlOrMeta+a");
      await page.getByRole("combobox", { name: "字体", exact: true }).click();
      await page.getByRole("textbox", { name: "搜索字体", exact: true }).fill("思源黑体");
      await page.getByRole("option", { name: "思源黑体", exact: true }).click();
      await font.started;
      await expect(page.getByRole("listbox", { name: "字体", exact: true })).toHaveAttribute("aria-busy", "true");
      await page.keyboard.press("Escape");
      font.release();
      await expect.poll(() => snapshotFontFamilies(request, fixture.artifactId)).toContain(FONT_STACK);
      await expect(editor.locator('span[style*="font-family"]')).toHaveText("search target");
      await page.getByRole("button", { name: "撤销", exact: true }).click();
      await expect.poll(() => snapshotFontFamilies(request, fixture.artifactId)).toEqual([]);
      await expect(editor).toHaveText("search target");
    } finally { font.release(); }
  });

  test("changing the model during font loading rejects the stale target without setting a typing font", async ({ page, request }) => {
    await openDocument(page, fixture.artifactId);
    const editor = page.locator(EDITOR).first();
    await editor.click(); await page.keyboard.type("before");
    await waitForPersistedText(request, fixture.artifactId, "before");
    const font = await delayChineseFont(page);
    try {
      await page.keyboard.press("ControlOrMeta+a");
      await page.getByRole("combobox", { name: "字体", exact: true }).click();
      await page.getByRole("option", { name: "思源黑体", exact: true }).click();
      await font.started;
      await expect(page.getByRole("listbox", { name: "字体", exact: true })).toHaveAttribute("aria-busy", "true");
      await page.keyboard.press("Escape");
      await editor.click(); await page.keyboard.press("ControlOrMeta+ArrowRight"); await page.keyboard.type("X");
      await waitForPersistedText(request, fixture.artifactId, "beforeX");
      font.release();
      await expect(page.getByRole("alert")).toContainText("正文已变化，请重新选择文字后设置字体。");
      expect(await snapshotFontFamilies(request, fixture.artifactId)).toEqual([]);
      await page.keyboard.type("Y");
      await waitForPersistedText(request, fixture.artifactId, "beforeXY");
      expect(await snapshotFontFamilies(request, fixture.artifactId)).toEqual([]);
    } finally { font.release(); }
  });
});
