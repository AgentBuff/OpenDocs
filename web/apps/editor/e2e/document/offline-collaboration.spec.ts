import { downloadDraft } from "../support/offlineDraft.js";
import { checkedControl } from "../support/toolbarChecks.js";
import { readFile } from "node:fs/promises";
import { expect, test } from "@playwright/test";
import { createDocumentFixture, deleteFixture, openDocument, waitForPersistedText, readDocumentText, readArtifactRevision, type DocumentFixture } from "../support/fixtures.js";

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
    const count = reopened.locator(".statusbar__stat-trigger");
    await expect(count).toHaveText("1 个字");
    await count.click();
    await reopened.getByRole("button", { name: "字符数（不计空格）", exact: true }).click();
    await expect(count).toHaveText("17 个字符 (不计空格)");
    await downloadDraft(reopened, fixture.artifactId, "document", "OFFLINE_RECOVERED");
    checkedControl("文档", "离线同步", "下载本地草稿");
    expect(await readDocumentText(request, fixture.artifactId)).toContain("ONLINE_BASE");
    await context.setOffline(false); await waitForPersistedText(request, fixture.artifactId, "OFFLINE_RECOVERED");
    await expect(reopened.locator(".editor__status")).toHaveText("所有更改已保存");
    await expect(reopened.getByRole("button", { name: "下载本地草稿" })).toHaveCount(0);
    await expect(count).toHaveText("17 个字符 (不计空格)");
  });
  test("compares two offline paragraphs against a second browser and requires review after a later save", async ({ page, context, browser, baseURL, request }, testInfo) => {
    const id = fixture.artifactId;
    page.on("dialog", dialog => void dialog.accept());
    await openDocument(page, id);
    const paragraphs = page.locator(".block-row__content");
    await paragraphs.first().fill("活动安排");
    await paragraphs.first().press("End");
    await paragraphs.first().press("Enter");
    await paragraphs.nth(1).fill("集合时间");
    await waitForPersistedText(request, id, "集合时间");
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    await expect(page.locator("html")).toHaveAttribute("data-offline-shell", "ready");
    const peer = await browser.newPage({ baseURL });
    try {
      await openDocument(peer, id);
      const other = peer.locator(".block-row__content");
      await expect(other.nth(1)).toHaveText("集合时间");
      await context.setOffline(true);
      await paragraphs.first().fill("周六徒步");
      await paragraphs.nth(1).fill("上午九点");
      await other.first().fill("周日骑行");
      await other.nth(1).fill("上午八点");
      await waitForPersistedText(request, id, "上午八点");
      await context.setOffline(false);
      const review = page.getByRole("region", { name: "保存冲突" });
      const first = review.getByRole("group", { name: "第 1 段" });
      const second = review.getByRole("group", { name: "第 2 段" });
      await expect(first).toContainText("周六徒步"); await expect(first).toContainText("周日骑行");
      await expect(second).toContainText("上午九点"); await expect(second).toContainText("上午八点");
      const local = first.getByRole("radio", { name: "本地未保存内容" });
      const remote = second.getByRole("radio", { name: "其他编辑者已保存内容" });
      const apply = review.getByRole("button", { name: "应用所选版本" });
      await local.check(); await expect(apply).toBeDisabled(); await remote.check();
      await expect(review).not.toContainText("请完成后再保存");
      await other.nth(1).fill("上午八点半");
      await waitForPersistedText(request, id, "上午八点半");
      const revision = await readArtifactRevision(request, id);
      await apply.click();
      await expect(second).toContainText("上午八点半");
      await expect(remote).not.toBeChecked(); await expect(local).not.toBeChecked();
      await expect(paragraphs.first()).toHaveAttribute("contenteditable", "false");
      expect(await readArtifactRevision(request, id)).toBe(revision);
      await local.check(); await remote.check();
      await expect(first.locator("strong")).toBeInViewport({ ratio: 1 });
      await expect(apply).toBeInViewport({ ratio: 1 });
      const [download] = await Promise.all([
        page.waitForEvent("download"),
        review.getByRole("button", { name: "下载本地草稿" }).click(),
      ]);
      const draft = JSON.parse(await readFile(await download.path(), "utf8"));
      expect(draft.artifact.artifactId).toBe(id);
      expect(draft.artifact.payload.data.blocks.map((block: { content: { text: string } }) => block.content.text))
        .toEqual(["周六徒步", "上午九点"]);
      expect(await readArtifactRevision(request, id)).toBe(revision);
      await testInfo.attach("逐段比较与选择", { body: await review.screenshot(), contentType: "image/png" });
      await apply.click();
      await expect(review).toHaveCount(0);
      await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
      await expect(other.first()).toHaveText("周六徒步"); await expect(other.nth(1)).toHaveText("上午八点半");
      expect(await readArtifactRevision(request, id)).toBe(revision + 1);
      await page.reload();
      await expect(paragraphs.first()).toHaveText("周六徒步"); await expect(paragraphs.nth(1)).toHaveText("上午八点半");
    } finally { await peer.close(); }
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
