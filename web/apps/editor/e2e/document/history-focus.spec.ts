import { expect, test, type Page } from "@playwright/test";

import {
  createDocumentFixture,
  deleteFixture,
  openDocument,
  readArtifactRevision,
  readDocumentText,
  waitForPersistedText,
  type DocumentFixture,
} from "../support/fixtures.js";

const CONTENT = '.block-row__content[contenteditable="true"]';

async function typeSavedText(page: Page, text: string) {
  await page.locator(CONTENT).first().click();
  await page.keyboard.type(text);
}

async function expectEditingFocus(page: Page) {
  // Read immediately after the ready commit. Retrying until a later animation
  // frame would conceal the race between history unlock and DOM remount.
  expect(await page.evaluate(() => document.activeElement?.matches('.block-row__content[contenteditable="true"]'))).toBe(true);
}

test.describe("History focus lifecycle", () => {
  let fixture: DocumentFixture;

  test.beforeEach(async ({ request }) => {
    fixture = await createDocumentFixture(request, "E2E history focus");
  });

  test.afterEach(async ({ request }) => {
    await deleteFixture(request, fixture);
  });

  test("undo and immediate keyboard redo work while animation callbacks are suspended", async ({ page, request }) => {
    await openDocument(page, fixture.artifactId);
    await typeSavedText(page, "history focus survives");
    await waitForPersistedText(request, fixture.artifactId, "history focus survives");
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    const revisionBefore = await readArtifactRevision(request, fixture.artifactId);

    await page.evaluate(() => {
      // Model a browser whose next frame is delayed. React's committed DOM,
      // network and keyboard events remain live; focus must not rely on rAF.
      window.requestAnimationFrame = () => 0;
    });
    await page.keyboard.press("ControlOrMeta+z");
    await expect.poll(() => readDocumentText(request, fixture.artifactId)).toBe("");
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    await expectEditingFocus(page);

    await page.keyboard.press("ControlOrMeta+Shift+z");
    await waitForPersistedText(request, fixture.artifactId, "history focus survives");
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    await expectEditingFocus(page);
    expect(await readArtifactRevision(request, fixture.artifactId)).toBe(revisionBefore + 2);
    await expect(page.locator(CONTENT).first()).toHaveText("history focus survives");
  });

  test("a title click during history loading retains ownership of keyboard focus", async ({ page, request }) => {
    await openDocument(page, fixture.artifactId);
    await typeSavedText(page, "leave my new focus alone");
    await waitForPersistedText(request, fixture.artifactId, "leave my new focus alone");
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");

    let releaseSnapshot!: () => void;
    const released = new Promise<void>((resolve) => { releaseSnapshot = resolve; });
    let snapshotRequested!: () => void;
    const requested = new Promise<void>((resolve) => { snapshotRequested = resolve; });
    await page.route(`**/api/artifacts/${fixture.artifactId}/snapshot`, async (route) => {
      snapshotRequested();
      await released;
      await route.continue();
    });
    try {
      await page.keyboard.press("ControlOrMeta+z");
      await requested;
      await expect(page.locator(".block-editor__loading")).toBeVisible();
      const title = page.getByRole("textbox", { name: "文档标题" });
      await title.click();
      await expect(title).toBeFocused();
      releaseSnapshot();
      await expect(page.locator(CONTENT).first()).toBeVisible();
      await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
      expect(await title.evaluate((element) => document.activeElement === element)).toBe(true);
      await page.keyboard.press("ControlOrMeta+a");
      await page.keyboard.type("Title keeps keyboard focus");
      await expect(title).toHaveValue("Title keeps keyboard focus");
      expect(await readDocumentText(request, fixture.artifactId)).toBe("");
    } finally {
      releaseSnapshot();
    }
  });
});
