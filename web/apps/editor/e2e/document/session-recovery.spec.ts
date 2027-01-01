import { downloadDraft } from "../support/offlineDraft.js";
import { checkedControl } from "../support/toolbarChecks.js";
import { expect, test, type APIRequestContext, type Page } from "@playwright/test";

import {
  createDocumentFixture, deleteFixture, openDocument, readArtifactRevision,
  readDocumentText, waitForPersistedText, type DocumentFixture,
} from "../support/fixtures.js";
import { blockMenuTrigger } from "../support/selectors.js";

const artifacts = "http://127.0.0.1:8788/api/artifacts";
const paragraph = ".block-row__content";
const richText = (text: string) => ({ text, runs: [] });

async function snapshot(request: APIRequestContext, id: string) {
  const response = await request.get(`${artifacts}/${id}/snapshot`);
  expect(response.ok()).toBeTruthy();
  return (await response.json()).artifact;
}

async function submit(request: APIRequestContext, id: string, revision: number, commands: unknown[]) {
  const transactionId = crypto.randomUUID();
  const response = await request.post(`${artifacts}/${id}/transactions`, {
    headers: { "if-match": `"${revision}"`, "x-transaction-id": transactionId },
    data: {
      protocolVersion: 1, artifactId: id, baseRevision: revision,
      transactionId, intentId: crypto.randomUUID(), actorId: "concurrent-editor", origin: "local",
      commands: commands.map((payload: any) => ({ commandId: crypto.randomUUID(), typeId: `document.${payload.type}`, payload })),
    },
  });
  expect(response.ok(), await response.text()).toBeTruthy();
}

async function acceptDeparture(page: Page) {
  page.on("dialog", (dialog) => void dialog.accept());
}

test.describe("Document exclusive history, conflicts, and durable autosave", () => {
  let fixture: DocumentFixture;

  test.beforeEach(async ({ request }) => { fixture = await createDocumentFixture(request, "E2E session recovery"); });
  test.afterEach(async ({ request }) => { await deleteFixture(request, fixture); });

  test("locks native text and table input for the entire undo request and resumes editing afterwards", async ({ page, request }) => {
    await openDocument(page, fixture.artifactId);
    await page.locator(paragraph).first().fill("SAVED_BEFORE_UNDO");
    await waitForPersistedText(request, fixture.artifactId, "SAVED_BEFORE_UNDO");
    await blockMenuTrigger(page, "打开块菜单").click();
    await page.getByLabel("插入表格").click();
    await page.getByRole("gridcell", { name: "2行2列表格" }).click();
    const cells = page.locator(".block-table__cell");
    await cells.first().fill("saved table");
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    let release!: () => void;
    const barrier = new Promise<void>((resolve) => { release = resolve; });
    let pending = false;
    await page.route("**/transactions", async (route) => {
      if (route.request().postDataJSON()?.origin === "undo") { pending = true; await barrier; }
      await route.continue();
    });
    try {
      await page.locator(paragraph).first().press("ControlOrMeta+z");
      await expect.poll(() => pending).toBe(true);
      await expect(page.locator(paragraph).first()).toHaveAttribute("contenteditable", "false");
      await expect(cells.first()).toHaveAttribute("contenteditable", "false");
      const accepted = await page.locator(paragraph).first().evaluate((element) => element.dispatchEvent(new InputEvent("beforeinput", { bubbles: true, cancelable: true, data: "LOST_INPUT", inputType: "insertText" })));
      expect(accepted).toBe(false);
      await page.locator(paragraph).first().press("x");
      await expect(page.locator(paragraph).first()).toContainText("SAVED_BEFORE_UNDO");
      release();
      await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
      await expect(page.locator(paragraph).first()).toHaveAttribute("contenteditable", "true");
      await page.locator(paragraph).first().fill("AFTER_UNDO");
      await waitForPersistedText(request, fixture.artifactId, "AFTER_UNDO");
      expect(await readDocumentText(request, fixture.artifactId)).not.toContain("LOST_INPUT");
    } finally { release(); }
  });

  test("recovers text refreshed before autosave using the original transaction id", async ({ page, request }) => {
    await openDocument(page, fixture.artifactId);
    await page.locator(paragraph).first().fill("UNSAVED_REFRESH_SURVIVOR");
    const { transactionId, manifestKey } = await page.evaluate((id) => {
      const owner = sessionStorage.getItem("open-office:document-draft-owner:v1")!;
      const suffix = `:v1:${encodeURIComponent(id)}:${encodeURIComponent(owner)}`;
      const manifestKey = Object.keys(localStorage).find(key => key.startsWith("open-office:document-draft:account:") && key.endsWith(suffix))!;
      const manifest = localStorage.getItem(manifestKey);
      return { transactionId: JSON.parse(manifest!).transactions[0].envelope.transactionId as string, manifestKey };
    }, fixture.artifactId);
    const submittedIds: string[] = [];
    page.on("request", (request) => {
      if (request.url().endsWith("/transactions")) submittedIds.push(request.postDataJSON().transactionId);
    });
    await acceptDeparture(page);
    await page.reload();
    await expect(page.locator(paragraph).first()).toContainText("UNSAVED_REFRESH_SURVIVOR");
    await waitForPersistedText(request, fixture.artifactId, "UNSAVED_REFRESH_SURVIVOR");
    expect(submittedIds).toContain(transactionId);
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    expect(await page.evaluate(key => localStorage.getItem(key), manifestKey)).toBeNull();
  });

  test("warns before leaving a dirty document, even while its HTTP request is in flight", async ({ page }) => {
    await openDocument(page, fixture.artifactId);
    await page.locator(paragraph).first().fill("dirty departure");
    const prevented = await page.evaluate(() => {
      const event = new Event("beforeunload", { cancelable: true });
      return !window.dispatchEvent(event);
    });
    expect(prevented).toBe(true);
    let release!: () => void;
    const barrier = new Promise<void>((resolve) => { release = resolve; });
    let sending = false;
    await page.route("**/transactions", async (route) => { sending = true; await barrier; await route.continue(); });
    try {
      await expect.poll(() => sending).toBe(true);
      expect(await page.evaluate(() => !window.dispatchEvent(new Event("beforeunload", { cancelable: true })))).toBe(true);
    } finally { release(); }
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    expect(await page.evaluate(() => window.dispatchEvent(new Event("beforeunload", { cancelable: true })))).toBe(true);
  });

  test("captures an unfinished IME draft before refreshing", async ({ page, request }) => {
    await openDocument(page, fixture.artifactId);
    const editor = page.locator(paragraph).first();
    await editor.focus();
    await editor.evaluate((element) => {
      element.dispatchEvent(new CompositionEvent("compositionstart", { bubbles: true }));
      element.textContent = "输入法恢复草稿";
      element.dispatchEvent(new InputEvent("input", { bubbles: true, isComposing: true, inputType: "insertCompositionText" }));
    });
    await acceptDeparture(page);
    await page.reload();
    await expect(page.locator(paragraph).first()).toContainText("输入法恢复草稿");
    await waitForPersistedText(request, fixture.artifactId, "输入法恢复草稿");
  });

  for (const exhausted of [false, true]) {
    test(exhausted ? "服务繁忙重试耗尽后可手动保存同一笔草稿" : "服务繁忙时继续编辑，按顺序重试，刷新后无重复内容", async ({ page, request }) => {
      const id = fixture.artifactId;
      await openDocument(page, id);
      const body = page.locator(paragraph).first();
      const status = page.locator(".editor__status");
      const draft = page.getByRole("button", { name: "下载本地草稿" });
      const attempts: { transactionId: string; baseRevision: number }[] = [];
      let release!: () => void;
      const barrier = new Promise<void>((resolve) => { release = resolve; });
      const failures = exhausted ? 5 : 1;
      await page.route("**/transactions", async (route) => {
        attempts.push(route.request().postDataJSON());
        if (attempts.length <= failures) {
          return route.fulfill({
            status: 503,
            json: { error: "文档服务繁忙，请稍后重试", code: "database_busy", requestId: crypto.randomUUID(), retryable: true },
          });
        }
        if (!exhausted) await barrier;
        return route.continue();
      });
      const first = "第一项已核对";
      const final = exhausted ? first : first + "，第二项也完成了";
      try {
        await body.fill(first);
        if (exhausted) {
          await expect(status).toHaveText("服务繁忙，点击重试保存", { timeout: 15000 });
          expect(attempts).toHaveLength(failures);
        } else {
          await expect.poll(() => attempts.length).toBe(2);
          await expect(status).toHaveText("服务繁忙，正在重试保存…");
          await body.fill(final);
        }
        await expect(body).toHaveText(final);
        await expect(draft).toBeVisible();
        if (exhausted) {
          const alert = page.getByRole("alert").filter({ hasText: "已停止重试" });
          await expect(alert).toBeVisible();
          const headerButton = (await draft.boundingBox())!;
          expect((await alert.boundingBox())!.y).toBeGreaterThan(headerButton.y + headerButton.height);
        }
        await downloadDraft(page, id, "document", final);
        checkedControl("文档", "离线同步", "下载本地草稿");
        expect(await readArtifactRevision(request, id)).toBe(fixture.revision);
        if (exhausted) {
          expect(attempts).toHaveLength(failures);
          await expect(status).toHaveText("服务繁忙，点击重试保存");
          await status.click();
        }
      } finally { release(); }
      await expect(status).toHaveText("所有更改已保存");
      await expect(draft).toHaveCount(0);
      expect(attempts).toHaveLength(exhausted ? 6 : 3);
      if (exhausted) checkedControl("文档", "顶栏", "保存");
      for (const retry of attempts.slice(1, failures + 1)) expect(retry).toEqual(attempts[0]);
      if (!exhausted) {
        expect(attempts[2]!.transactionId).not.toBe(attempts[0]!.transactionId);
        expect(attempts[2]!.baseRevision).toBe(fixture.revision + 1);
      }
      expect(await readArtifactRevision(request, id)).toBe(fixture.revision + (exhausted ? 1 : 2));
      await page.reload();
      await expect(body).toHaveText(final);
    });
  }

  test("retries an already committed transaction after its response is lost without applying it twice", async ({ page, request }) => {
    let initial = await snapshot(request, fixture.artifactId);
    await submit(request, fixture.artifactId, initial.revision, [{ type: "insertQuote", blockId: "later-remote", index: 1, content: richText("OTHER_ORIGINAL") }]);
    await openDocument(page, fixture.artifactId);
    const before = await readArtifactRevision(request, fixture.artifactId);
    let committed = false;
    const transactionIds: string[] = [];
    await page.route("**/transactions", async (route) => {
      transactionIds.push(route.request().postDataJSON().transactionId);
      if (!committed) {
        const response = await route.fetch();
        expect(response.ok()).toBeTruthy();
        committed = true;
        await route.abort("failed");
      } else await route.continue();
    });
    await page.locator(paragraph).first().fill("ACK_LOST_SURVIVOR");
    await expect.poll(() => committed).toBe(true);
    await submit(request, fixture.artifactId, before + 1, [{ type: "replaceBlockText", blockId: "later-remote", content: richText("REMOTE_AFTER_LOST_ACK") }]);
    await acceptDeparture(page);
    await page.reload();
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    await expect(page.locator(paragraph).first()).toContainText("ACK_LOST_SURVIVOR");
    await expect(page.locator(paragraph).nth(1)).toContainText("REMOTE_AFTER_LOST_ACK");
    expect(transactionIds.length).toBeGreaterThan(1);
    expect(new Set(transactionIds).size).toBe(1);
    expect(await readArtifactRevision(request, fixture.artifactId)).toBe(before + 2);
  });

  for (const choice of ["local", "remote"] as const) {
    test(`retains overlapping block edits across refresh and resolves the explicit ${choice} choice`, async ({ page, request }) => {
      const original = await snapshot(request, fixture.artifactId);
      const blockId = original.payload.data.root[0];
      await openDocument(page, fixture.artifactId);
      await page.locator(paragraph).first().fill("LOCAL_TEXT");
      await submit(request, fixture.artifactId, original.revision, [{ type: "replaceBlockText", blockId, content: richText("REMOTE_TEXT") }]);
      const conflict = page.getByRole("region", { name: "保存冲突" });
      await expect(conflict).toContainText("LOCAL_TEXT");
      await expect(conflict).toContainText("REMOTE_TEXT");
      expect(await readDocumentText(request, fixture.artifactId)).toContain("REMOTE_TEXT");
      await expect(page.locator(paragraph).first()).toHaveAttribute("contenteditable", "false");
      await acceptDeparture(page);
      await page.reload();
      await expect(conflict).toContainText("LOCAL_TEXT");
      await expect(conflict).toContainText("REMOTE_TEXT");
      await page.getByRole("button", { name: choice === "local" ? "保存本地版本" : "采用远端版本", exact: true }).click();
      await expect(conflict).toHaveCount(0);
      await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
      await expect(page.locator(paragraph).first()).toContainText(choice === "local" ? "LOCAL_TEXT" : "REMOTE_TEXT");
      expect(await readDocumentText(request, fixture.artifactId)).toContain(choice === "local" ? "LOCAL_TEXT" : "REMOTE_TEXT");
    });
  }

  test("rebases a different-block edit without losing either editor's content", async ({ page, request }) => {
    let original = await snapshot(request, fixture.artifactId);
    await submit(request, fixture.artifactId, original.revision, [{ type: "insertQuote", blockId: "other", index: 1, content: richText("OTHER_ORIGINAL") }]);
    original = await snapshot(request, fixture.artifactId);
    await openDocument(page, fixture.artifactId);
    await page.locator(paragraph).first().fill("LOCAL_DIFFERENT_BLOCK");
    await submit(request, fixture.artifactId, original.revision, [{ type: "replaceBlockText", blockId: "other", content: richText("REMOTE_DIFFERENT_BLOCK") }]);
    await waitForPersistedText(request, fixture.artifactId, "LOCAL_DIFFERENT_BLOCK");
    expect(await readDocumentText(request, fixture.artifactId)).toContain("REMOTE_DIFFERENT_BLOCK");
    await expect(page.getByRole("region", { name: "保存冲突" })).toHaveCount(0);
    await expect(page.locator(paragraph).nth(1)).toContainText("REMOTE_DIFFERENT_BLOCK");
  });

  test("a remote conflict choice keeps safe local changes in a different block", async ({ page, request }) => {
    let original = await snapshot(request, fixture.artifactId);
    await submit(request, fixture.artifactId, original.revision, [{ type: "insertQuote", blockId: "safe-local", index: 1, content: richText("SAFE_ORIGINAL") }]);
    original = await snapshot(request, fixture.artifactId);
    await openDocument(page, fixture.artifactId);
    let release!: () => void;
    const barrier = new Promise<void>((resolve) => { release = resolve; });
    let sending = false;
    await page.route("**/transactions", async (route) => {
      if (!sending) { sending = true; await barrier; }
      await route.continue();
    });
    try {
      await page.locator(paragraph).first().fill("LOCAL_CONFLICT");
      await expect.poll(() => sending).toBe(true);
      await page.locator(paragraph).nth(1).fill("SAFE_LOCAL_DRAFT");
      await submit(request, fixture.artifactId, original.revision, [{ type: "replaceBlockText", blockId: original.payload.data.root[0], content: richText("REMOTE_CONFLICT") }]);
      release();
      await expect(page.getByRole("region", { name: "保存冲突" })).toContainText("LOCAL_CONFLICT");
      await page.getByRole("button", { name: "采用远端版本", exact: true }).click();
      await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
      expect(await readDocumentText(request, fixture.artifactId)).toContain("REMOTE_CONFLICT");
      expect(await readDocumentText(request, fixture.artifactId)).toContain("SAFE_LOCAL_DRAFT");
      await expect(page.locator(paragraph).nth(1)).toContainText("SAFE_LOCAL_DRAFT");
    } finally { release(); }
  });

  test("protects overlapping table-cell text instead of silently replacing the remote cell", async ({ page, request }) => {
    await openDocument(page, fixture.artifactId);
    await blockMenuTrigger(page, "插入块").click();
    await page.getByLabel("插入表格").click();
    await page.getByRole("gridcell", { name: "2行2列表格" }).click();
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    const original = await snapshot(request, fixture.artifactId);
    const table = original.payload.data.blocks.find((block: any) => block.data.type === "table");
    const row = table.data.data.rows[0];
    const cell = row.cells[0];
    await page.locator(".block-table__cell").first().fill("LOCAL_CELL");
    await submit(request, fixture.artifactId, original.revision, [{ type: "replaceTableCellText", blockId: table.id, rowId: row.id, cellId: cell.id, content: richText("REMOTE_CELL") }]);
    await expect(page.getByRole("region", { name: "保存冲突" })).toContainText("LOCAL_CELL");
    await expect(page.getByRole("region", { name: "保存冲突" })).toContainText("REMOTE_CELL");
    const current = await snapshot(request, fixture.artifactId);
    expect(current.payload.data.blocks.find((block: any) => block.id === table.id).data.data.rows[0].cells[0].content.text).toBe("REMOTE_CELL");
    await page.getByRole("button", { name: "保存本地版本", exact: true }).click();
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    await expect(page.locator(".block-table__cell").first()).toContainText("LOCAL_CELL");
  });

  for (const failure of ["quota", "denied"] as const) {
    test(`continues loading and online saving when local draft storage is ${failure}`, async ({ page, request }) => {
      await page.addInitScript((kind) => {
        const method = kind === "quota" ? "setItem" : "getItem";
        const original = Storage.prototype[method];
        Object.defineProperty(Storage.prototype, method, { value: function (key: string, value?: string) {
          if (key.startsWith("open-office:document-draft:")) {
            throw new DOMException("Storage unavailable", kind === "quota" ? "QuotaExceededError" : "SecurityError");
          }
          return method === "setItem"
            ? (original as Storage["setItem"]).call(this, key, value!)
            : (original as Storage["getItem"]).call(this, key);
        } });
      }, failure);
      await openDocument(page, fixture.artifactId);
      await page.locator(paragraph).first().fill(`ONLINE_WITH_${failure}`);
      const warning = failure === "quota" ? "浏览器无法保存本地恢复草稿" : "无法读取浏览器恢复草稿";
      await expect(page.getByRole("status").filter({ hasText: warning })).toBeVisible();
      await waitForPersistedText(request, fixture.artifactId, `ONLINE_WITH_${failure}`);
      await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
      await expect(page.locator(paragraph).first()).toContainText(`ONLINE_WITH_${failure}`);
    });
  }
});
