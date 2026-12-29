import { expect, test, type APIRequestContext, type Page } from "@playwright/test";
import type { DocumentCommand, SnapshotEnvelope } from "@open-office/schema/artifact";
import type { DocumentReviewPage } from "@open-office/schema/api";
import { createDocumentFixture, deleteFixture, openDocument, type DocumentFixture } from "../support/fixtures.js";

const endpoint = "http://127.0.0.1:8788/api/artifacts";
async function snapshot(request: APIRequestContext, id: string) {
  const response = await request.get(`${endpoint}/${id}/snapshot`);
  const result = await response.json() as SnapshotEnvelope;
  if (result.artifact.payload.kind !== "document") throw new Error("not a document");
  return { revision: result.artifact.revision, model: result.artifact.payload.data };
}
async function reviews(request: APIRequestContext, id: string): Promise<DocumentReviewPage> {
  return await (await request.get(`${endpoint}/${id}/reviews`)).json() as DocumentReviewPage;
}
async function transact(request: APIRequestContext, id: string, commands: DocumentCommand[]) {
  const { revision } = await snapshot(request, id); const transactionId = crypto.randomUUID();
  const response = await request.post(`${endpoint}/${id}/transactions`, {
    headers: { "if-match": `"${revision}"`, "x-transaction-id": transactionId },
    data: { protocolVersion: 1, artifactId: id, baseRevision: revision, transactionId, intentId: crypto.randomUUID(), actorId: "cross-review", origin: "local", commands: commands.map(payload => ({ commandId: crypto.randomUUID(), typeId: `document.${payload.type}`, payload })) },
  });
  expect(response.ok(), await response.text()).toBeTruthy();
}
async function select(page: Page) {
  await page.locator('.block-row__content[contenteditable="true"]').first().focus();
  await page.evaluate(() => {
    const roots = document.querySelectorAll('.block-row__content[contenteditable="true"]');
    const first = document.createTreeWalker(roots[0], NodeFilter.SHOW_TEXT).nextNode()!;
    const last = document.createTreeWalker(roots[2], NodeFilter.SHOW_TEXT).nextNode()!;
    const range = document.createRange(); range.setStart(first, 1); range.setEnd(last, 2);
    window.getSelection()?.removeAllRanges(); window.getSelection()?.addRange(range);
    document.dispatchEvent(new Event("selectionchange"));
  });
}
const panel = (page: Page) => page.getByRole("complementary", { name: "文档审阅" });
async function compose(page: Page, body: string) {
  await select(page); await page.getByRole("button", { name: "审阅", exact: true }).click();
  await expect(panel(page)).toContainText("已选择3段");
  await panel(page).getByPlaceholder("评论内容，可使用 @用户ID").fill(body);
}

test.describe("cross-paragraph comment references and offline drafts", () => {
  let fixture: DocumentFixture;
  let firstId: string;
  test.beforeEach(async ({ request }) => {
    fixture = await createDocumentFixture(request, "E2E cross paragraph review");
    const first = (await snapshot(request, fixture.artifactId)).model.blocks[0]; firstId = first.id;
    await transact(request, fixture.artifactId, [
      { type: "replaceBlockText", blockId: first.id, content: { text: "A中🙂Z", runs: [] } },
      ...["", "尾文字", "unrelated"].map((text, index): DocumentCommand => ({ type: "insertBlock", index: index + 1, block: { ...first, id: ["empty", "last", "unrelated"][index], content: { text, runs: [] } } })),
    ]);
  });
  test.afterEach(async ({ request }) => { await deleteFixture(request, fixture); });

  test("an open document reflects an accepted multi-paragraph suggestion without reloading or adding a revision", async ({ page, request }) => {
    const before = await snapshot(request, fixture.artifactId);
    await openDocument(page, fixture.artifactId);
    await compose(page, "请逐段更新");
    await panel(page).getByPlaceholder("建议替换为…").fill("修改\n补充\n末");
    await panel(page).getByRole("button", { name: "提出建议", exact: true }).click();
    await expect.poll(async () => (await reviews(request, fixture.artifactId)).threads.length).toBe(1);
    const [thread] = (await reviews(request, fixture.artifactId)).threads;
    const response = await request.patch(`${endpoint}/${fixture.artifactId}/reviews/${thread.threadId}`, { data: { state: "accepted", expectedStateVersion: thread.stateVersion } });
    expect(response.status()).toBe(204);
    await expect(page.locator('[data-block-id="empty"] .block-row__content')).toHaveText("补充");
    await expect(page.locator('[data-block-id="last"] .block-row__content')).toHaveText("末字");
    expect((await snapshot(request, fixture.artifactId)).revision).toBe(before.revision + 1);
  });
  test("persists Unicode/empty-paragraph ranges without a snapshot write and highlights all ranges after reload", async ({ page, request }) => {
    const before = await snapshot(request, fixture.artifactId);
    await openDocument(page, fixture.artifactId); await compose(page, "检查跨段 @reviewer");
    await panel(page).getByPlaceholder("建议替换为…").fill("禁止跨段替换");
    await expect(panel(page).getByRole("button", { name: "提出建议", exact: true })).toBeDisabled();
    await panel(page).getByRole("button", { name: "添加评论", exact: true }).click();
    await expect.poll(async () => (await reviews(request, fixture.artifactId)).threads.length).toBe(1);
    const thread = (await reviews(request, fixture.artifactId)).threads[0];
    expect(thread.anchor?.ranges).toEqual([{ blockId: firstId, start: 1, end: 4 }, { blockId: "empty", start: 0, end: 0 }, { blockId: "last", start: 0, end: 2 }]);
    expect(thread.quotedText).toBe("中🙂Z\n\n尾文"); expect(thread.messages[0].mentions).toEqual(["reviewer"]);
    expect(await snapshot(request, fixture.artifactId)).toEqual(before);
    // Only the comment was submitted. The unsent replacement restores the
    // review drawer asynchronously, so toggling it during startup can close it.
    await expect(panel(page).locator("[data-review-thread-id]")).toContainText("检查跨段");
    await page.reload();
    await expect(panel(page).getByPlaceholder("建议替换为…")).toHaveValue("禁止跨段替换");
    await panel(page).getByRole("button", { name: "定位引用", exact: true }).click();
    await expect(page.locator('[data-review-active="true"]')).toHaveCount(3);
    await expect(page.locator('[data-block-id="empty"] [data-review-active="true"]')).toHaveCount(1);
  });

  test("unrelated edits preserve references; anchored changes and deleted paragraphs clearly invalidate them", async ({ page, request }) => {
    await openDocument(page, fixture.artifactId); await compose(page, "保留原引用");
    await panel(page).getByRole("button", { name: "添加评论", exact: true }).click();
    await expect.poll(async () => (await reviews(request, fixture.artifactId)).threads.length).toBe(1);
    await transact(request, fixture.artifactId, [{ type: "replaceBlockText", blockId: "unrelated", content: { text: "changed outside", runs: [] } }]);
    await page.reload(); await page.getByRole("button", { name: "审阅", exact: true }).click();
    await expect(panel(page).locator('[data-review-thread-id]')).toContainText("引用有效");
    await expect(panel(page).getByRole("button", { name: "定位引用", exact: true })).toBeEnabled();
    await transact(request, fixture.artifactId, [{ type: "replaceBlockText", blockId: firstId, content: { text: "B中文Z", runs: [] } }]);
    await expect(panel(page).locator('[data-review-thread-id]')).toContainText("引用文字已变化");
    await expect(panel(page).getByRole("button", { name: "定位引用", exact: true })).toHaveCount(0);
    await expect(panel(page).locator("blockquote")).toHaveText("中🙂Z\n\n尾文");
    await transact(request, fixture.artifactId, [{ type: "deleteBlock", blockId: "empty" }]);
    await expect(panel(page).locator('[data-review-thread-id]')).toContainText("引用已失效");
  });

  test("failed submission and unsent edits survive reload, then retry exactly once", async ({ page, request }) => {
    const before = await snapshot(request, fixture.artifactId);
    await page.route(`**/api/artifacts/${fixture.artifactId}/reviews`, async route => route.request().method() === "POST" ? route.fulfill({ status: 503, contentType: "application/json", body: JSON.stringify({ error: "temporary offline" }) }) : route.continue());
    await openDocument(page, fixture.artifactId); await compose(page, "断线后保留此批注");
    await panel(page).getByRole("button", { name: "添加评论", exact: true }).click();
    await expect(panel(page)).toContainText("批注发送失败");
    await page.reload();
    await expect(panel(page).getByPlaceholder("评论内容，可使用 @用户ID")).toHaveValue("断线后保留此批注");
    await expect(panel(page)).toContainText("已选择3段");
    await page.unroute(`**/api/artifacts/${fixture.artifactId}/reviews`);
    await page.evaluate(() => window.dispatchEvent(new Event("online")));
    await expect.poll(async () => (await reviews(request, fixture.artifactId)).threads.length, { timeout: 12000 }).toBe(1);
    await expect(panel(page).getByPlaceholder("评论内容，可使用 @用户ID")).toHaveValue("");
    await expect(panel(page).getByText("待发送批注已保留", { exact: false })).toHaveCount(0);
    expect(await snapshot(request, fixture.artifactId)).toEqual(before);
  });

  test("a lost success response reuses its durable IDs without duplicating the server comment", async ({ page, request }) => {
    let loseResponse = true;
    await page.route(`**/api/artifacts/${fixture.artifactId}/reviews`, async route => {
      if (route.request().method() !== "POST" || !loseResponse) { await route.continue(); return; }
      const response = await route.fetch(); expect(response.status()).toBe(201); await route.abort("failed");
    });
    await openDocument(page, fixture.artifactId); await compose(page, "服务器已收到但响应丢失");
    await panel(page).getByRole("button", { name: "添加评论", exact: true }).click();
    await expect(panel(page)).toContainText("批注发送失败");
    const original = (await reviews(request, fixture.artifactId)).threads[0].threadId;
    loseResponse = false; await page.reload();
    await expect(panel(page).getByPlaceholder("评论内容，可使用 @用户ID")).toHaveValue("", { timeout: 12000 });
    const result = await reviews(request, fixture.artifactId); expect(result.threads.map(thread => thread.threadId)).toEqual([original]);
  });

  test("a reply survives a lost acknowledgement and a queued resolution syncs after closing the review panel", async ({ page, request }) => {
    const before = await snapshot(request, fixture.artifactId);
    await openDocument(page, fixture.artifactId);
    await compose(page, "请确认正文");
    await panel(page).getByRole("button", { name: "添加评论", exact: true }).click();
    const thread = panel(page).locator("[data-review-thread-id]");
    await expect(thread).toContainText("请确认正文");
    let loseAck = true;
    const messageIds: string[] = [];
    await page.route(`**/api/artifacts/${fixture.artifactId}/reviews/*/messages`, async route => {
      messageIds.push(route.request().postDataJSON().messageId);
      if (!loseAck) { await route.continue(); return; }
      const ack = await route.fetch();
      expect(ack.status()).toBe(201);
      await route.abort("failed");
    });
    await thread.getByRole("textbox").fill("已核对 @reviewer");
    await thread.getByRole("button", { name: "回复", exact: true }).click();
    await expect.poll(async () => (await reviews(request, fixture.artifactId)).threads[0].messages.length).toBe(2);
    await thread.getByRole("button", { name: "解决", exact: true }).click();
    await page.reload();
    await expect(panel(page).getByRole("region", { name: "待同步审阅操作" })).toContainText("已核对 @reviewer");
    await panel(page).getByRole("button", { name: "关闭", exact: true }).click();
    loseAck = false;
    await page.evaluate(() => window.dispatchEvent(new Event("online")));
    await expect.poll(async () => (await reviews(request, fixture.artifactId)).threads[0].state).toBe("resolved");
    const result = (await reviews(request, fixture.artifactId)).threads[0];
    expect(new Set(messageIds).size).toBe(1);
    expect(result.messages).toHaveLength(2);
    expect(result.messages[1].mentions).toEqual(["reviewer"]);
    expect(result.stateVersion).toBe(1);
    expect(await snapshot(request, fixture.artifactId)).toEqual(before);
  });

  test("remote revision change preserves a queued draft for explicit reselection", async ({ page, request }) => {
    await page.route(`**/api/artifacts/${fixture.artifactId}/reviews`, async route => route.request().method() === "POST" ? route.fulfill({ status: 503, contentType: "application/json", body: JSON.stringify({ error: "offline" }) }) : route.continue());
    await openDocument(page, fixture.artifactId); await compose(page, "冲突草稿不得误锚");
    await panel(page).getByRole("button", { name: "添加评论", exact: true }).click(); await expect(panel(page)).toContainText("批注发送失败");
    await transact(request, fixture.artifactId, [{ type: "replaceBlockText", blockId: firstId, content: { text: "A新的内容Z", runs: [] } }]);
    await page.unroute(`**/api/artifacts/${fixture.artifactId}/reviews`);
    await panel(page).getByRole("button", { name: "重试发送批注", exact: true }).click();
    await expect(panel(page)).toContainText("文档版本已变化，评论草稿已保留");
    await expect(panel(page).getByRole("button", { name: "添加评论", exact: true })).toBeDisabled();
    expect((await reviews(request, fixture.artifactId)).threads).toHaveLength(0);
    await page.reload(); await select(page); await panel(page).getByRole("button", { name: "使用当前选区", exact: true }).click();
    await panel(page).getByRole("button", { name: "添加评论", exact: true }).click();
    await expect.poll(async () => (await reviews(request, fixture.artifactId)).threads[0]?.messages[0].body).toBe("冲突草稿不得误锚");
  });
});
