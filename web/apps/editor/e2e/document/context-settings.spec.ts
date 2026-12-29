import { expect, test, type APIRequestContext, type Page } from "@playwright/test";
import type { DocumentCommand, SnapshotEnvelope } from "@open-office/schema/artifact";
import { checkedControl } from "../support/toolbarChecks.js";
import { delayChineseFont } from "../support/fontLoading.js";
import { createDocumentFixture, deleteFixture, openDocument, type DocumentFixture } from "../support/fixtures.js";

const endpoint = "http://127.0.0.1:8788/api/artifacts";
async function readModel(request: APIRequestContext, id: string) {
  const response = await request.get(`${endpoint}/${id}/snapshot`);
  const snapshot = await response.json() as SnapshotEnvelope;
  if (snapshot.artifact.payload.kind !== "document") throw new Error("not a document");
  return { revision: snapshot.artifact.revision, model: snapshot.artifact.payload.data };
}
async function seed(request: APIRequestContext, id: string) {
  const current = await readModel(request, id);
  const first = current.model.blocks[0];
  const commands: DocumentCommand[] = [
    { type: "replaceBlockText", blockId: first.id, content: { text: "abc", runs: [] } },
    { type: "insertBlock", index: 1, block: { ...first, id: "second", content: { text: "def", runs: [] } } },
    { type: "insertBlock", index: 2, block: { ...first, id: "unselected", content: { text: "untouched", runs: [] } } },
  ];
  const transactionId = crypto.randomUUID();
  const response = await request.post(`${endpoint}/${id}/transactions`, {
    headers: { "if-match": `"${current.revision}"`, "x-transaction-id": transactionId },
    data: { protocolVersion: 1, artifactId: id, baseRevision: current.revision, transactionId, intentId: crypto.randomUUID(), actorId: "context-settings", origin: "local", commands: commands.map(payload => ({ commandId: crypto.randomUUID(), typeId: `document.${payload.type}`, payload })) },
  });
  expect(response.ok(), await response.text()).toBeTruthy();
  return (await readModel(request, id)).model;
}
async function select(page: Page, start: number, end: number, second = false) {
  await page.locator(".block-row__content").first().focus();
  await page.evaluate(({ start, end, second }) => {
    const roots = document.querySelectorAll(".block-row__content");
    const firstText = document.createTreeWalker(roots[0], NodeFilter.SHOW_TEXT).nextNode()!;
    const lastText = document.createTreeWalker(roots[second ? 1 : 0], NodeFilter.SHOW_TEXT).nextNode()!;
    const range = document.createRange(); range.setStart(firstText, start); range.setEnd(lastText, end);
    window.getSelection()?.removeAllRanges(); window.getSelection()?.addRange(range);
    document.dispatchEvent(new Event("selectionchange"));
  }, { start, end, second });
}
async function openMenu(page: Page, item: string) {
  const point = await page.evaluate(() => {
    const rect = window.getSelection()!.getRangeAt(0).getClientRects()[0];
    return { x: rect.x + Math.max(rect.width / 2, 0.2), y: rect.y + rect.height / 2 };
  });
  await page.mouse.click(point.x, point.y, { button: "right" });
  await page.getByRole("menuitem", { name: item, exact: true }).click();
}

test("空段落右键批注使用光标锚点，重开可见且不改正文", async ({ page, request }) => {
  const fixture = await createDocumentFixture(request, "E2E 空段落批注");
  const id = fixture.artifactId;
  try {
    const before = await readModel(request, id);
    await openDocument(page, id);
    const block = page.locator(".block-row__content").first();
    await expect(block).toHaveText("");
    await block.click({ button: "right" });
    await page.getByRole("menuitem", { name: "批注", exact: true }).click();
    const panel = page.getByRole("complementary", { name: "文档审阅" });
    const draft = panel.getByPlaceholder("评论内容，可使用 @用户ID");
    await draft.fill("段首批注");
    await panel.getByRole("button", { name: "添加评论", exact: true }).click();
    // The server may see the comment before this page receives its response.
    // Reload after the acknowledged save, not during pending draft recovery.
    await expect(draft).toHaveValue("");
    await expect(panel.locator("li").filter({ hasText: "段首批注" })).toHaveCount(1);
    await expect.poll(async () => {
      const response = await request.get(endpoint + "/" + id + "/reviews");
      return (await response.json()).threads.map((thread: { anchor: unknown }) => thread.anchor);
    }).toEqual([{ version: 2, ranges: [{ blockId: before.model.root[0], start: 0, end: 0 }], revision: before.revision }]);
    expect(await readModel(request, id)).toEqual(before);
    await page.reload();
    // The toolbar can appear before the editor has mounted the reloaded snapshot.
    await expect(block).toBeEditable();
    await expect(block).toHaveText("");
    const review = page.getByRole("button", { name: "审阅", exact: true });
    await expect(review).toHaveAttribute("aria-pressed", "false");
    await review.click();
    await expect(review).toHaveAttribute("aria-pressed", "true");
    await expect(panel.locator("li").filter({ hasText: "段首批注" })).toHaveCount(1);
    await expect(draft).toHaveValue("");
    expect(await readModel(request, id)).toEqual(before);
    checkedControl("文档", "空段落右键", "批注⌘⌥M");
  } finally { await deleteFixture(request, fixture); }
});

test.describe("Document context settings", () => {
  let fixture: DocumentFixture;
  test.beforeEach(async ({ request }) => { fixture = await createDocumentFixture(request, "E2E context settings"); await seed(request, fixture.artifactId); });
  test.afterEach(async ({ request }) => { await deleteFixture(request, fixture); });

  test("paragraph settings target the clicked paragraph without a text selection", async ({ page, request }) => {
    const before = (await readModel(request, fixture.artifactId)).model;
    await openDocument(page, fixture.artifactId); await select(page, 1, 1);
    await openMenu(page, "段落设置");
    const dialog = page.getByRole("dialog", { name: "段落", exact: true });
    await dialog.getByLabel("对齐方式").click();
    await page.getByRole("option", { name: "居中对齐", exact: true }).click();
    await dialog.getByRole("button", { name: "确定", exact: true }).click();
    await expect.poll(async () => (await readModel(request, fixture.artifactId)).model.blocks.map(block => block.presentation.align)).toEqual(["center", "justify", "justify"]);
    await page.getByRole("button", { name: "撤销", exact: true }).click();
    await expect.poll(async () => (await readModel(request, fixture.artifactId)).model).toEqual(before);
    checkedControl("文档", "空段落右键", "段落设置");
  });

  for (const compact of [false, true]) test((compact ? "compact toolbar" : "context menu") + " paragraph settings retain a cross-paragraph target while the dialog takes focus", async ({ page, request }) => {
    const before = (await readModel(request, fixture.artifactId)).model;
    await openDocument(page, fixture.artifactId);
    if (compact) {
      await page.getByRole("button", { name: "工具栏切换" }).click();
      await page.getByRole("menuitem", { name: "简约工具栏" }).click();
    }
    await select(page, 1, 2, true);
    if (compact) await page.locator(".editor__toolbar-bar").getByRole("button", { name: "段落设置" }).click();
    else await openMenu(page, "段落设置");
    const dialog = page.getByRole("dialog", { name: "段落", exact: true });
    await dialog.getByLabel("对齐方式").click();
    await page.getByRole("option", { name: "右对齐", exact: true }).click();
    await dialog.getByLabel("段前单位").selectOption("px");
    await dialog.getByRole("spinbutton", { name: "段前", exact: true }).fill("12");
    await dialog.getByRole("button", { name: "确定", exact: true }).click();
    await expect.poll(async () => (await readModel(request, fixture.artifactId)).model.blocks.map(block => [block.presentation.align, block.presentation.spacingBefore])).toEqual([["right", 12], ["right", 12], ["justify", 4]]);
    await page.reload(); await expect(page.locator(".block-row__content").nth(1)).toHaveCSS("text-align", "right");
    if (compact) checkedControl("文档", "简约", "段落设置");
    await page.getByRole("button", { name: "撤销", exact: true }).click();
    await expect.poll(async () => (await readModel(request, fixture.artifactId)).model).toEqual(before);
  });

  test("font settings preserve partial cross-paragraph ranges and apply one undoable batch", async ({ page, request }) => {
    const before = (await readModel(request, fixture.artifactId)).model;
    await openDocument(page, fixture.artifactId); await select(page, 1, 2, true);
    await openMenu(page, "字体设置");
    const dialog = page.getByRole("dialog", { name: "字体设置", exact: true });
    await dialog.getByRole("combobox", { name: "中文字体", exact: true }).click();
    await page.getByRole("option", { name: "思源黑体", exact: true }).click();
    await dialog.getByRole("spinbutton", { name: "字号", exact: true }).fill("24");
    await dialog.getByLabel("加粗", { exact: true }).check();
    await dialog.getByRole("button", { name: "确定", exact: true }).click();
    await expect(page.locator(".block-row__content strong")).toHaveText(["bc", "de"]);
    await expect.poll(async () => (await readModel(request, fixture.artifactId)).model.blocks.slice(0, 2).map(block => block.content?.runs.some(run => run.style.fontFamily === '"Noto Sans SC", sans-serif' && run.style.fontSize === 24 && run.style.bold))).toEqual([true, true]);
    await page.reload(); await expect(page.locator(".block-row__content strong")).toHaveText(["bc", "de"]);
    await page.getByRole("button", { name: "撤销", exact: true }).click();
    await expect.poll(async () => (await readModel(request, fixture.artifactId)).model).toEqual(before);
  });

  test("font settings at a caret only style subsequent input and cancel changes nothing", async ({ page, request }) => {
    const before = await readModel(request, fixture.artifactId);
    await openDocument(page, fixture.artifactId); await select(page, 1, 1);
    await openMenu(page, "字体设置");
    let dialog = page.getByRole("dialog", { name: "字体设置", exact: true });
    await dialog.getByLabel("加粗", { exact: true }).check(); await dialog.getByRole("button", { name: "取消", exact: true }).click();
    expect(await readModel(request, fixture.artifactId)).toEqual(before);
    await openMenu(page, "字体设置"); dialog = page.getByRole("dialog", { name: "字体设置", exact: true });
    await dialog.getByLabel("加粗", { exact: true }).check(); await dialog.getByRole("button", { name: "确定", exact: true }).click();
    expect(await readModel(request, fixture.artifactId)).toEqual(before);
    await page.keyboard.type("X");
    await expect(page.locator(".block-row__content").first()).toHaveText("aXbc");
    await expect(page.locator(".block-row__content strong")).toHaveText("X");
    await expect.poll(async () => (await readModel(request, fixture.artifactId)).model.blocks[0].content?.text).toBe("aXbc");
    await page.reload(); await expect(page.locator(".block-row__content strong")).toHaveText("X");
    checkedControl("文档", "空段落右键", "字体设置");
  });

  for (const source of ["右键", "插入栏", "审阅栏", "Ctrl+Alt+M", "Meta+Alt+M", "Option 字符"]) {
    test(source + "添加批注保留选区和正文版本", async ({ page, request }) => {
      const before = await readModel(request, fixture.artifactId);
      await openDocument(page, fixture.artifactId);
      if (source === "插入栏") await page.getByRole("tab", { name: "插入", exact: true }).click();
      if (source === "审阅栏") await page.getByRole("tab", { name: "审阅", exact: true }).click();
      await select(page, 1, 3);
      if (source === "右键") await openMenu(page, "批注");
      else if (source === "插入栏") await page.locator(".doc-ribbon__card").getByRole("button", { name: "批注", exact: true }).click();
      else if (source === "审阅栏") await page.getByRole("button", { name: "新建批注", exact: true }).click();
      else if (source === "Option 字符") {
        await page.locator(".block-row__content").first().dispatchEvent("keydown", {
          key: "µ", code: "KeyM", metaKey: true, altKey: true, bubbles: true, cancelable: true,
        });
      } else await page.keyboard.press(source === "Ctrl+Alt+M" ? "Control+Alt+m" : "Meta+Alt+m");
      const panel = page.getByRole("complementary", { name: "文档审阅" });
      await expect(panel).toContainText("已选择1段“bc”");
      await panel.getByPlaceholder("评论内容，可使用 @用户ID").fill("selected context comment");
      // The review outbox can display the comment before the server persists its anchor.
      const submitted = page.waitForResponse(response => response.request().method() === "POST" &&
        new URL(response.url()).pathname === `/api/artifacts/${fixture.artifactId}/reviews`);
      await panel.getByRole("button", { name: "添加评论", exact: true }).click();
      expect((await submitted).ok()).toBeTruthy();
      await expect(panel).toContainText("selected context comment");
      const response = await request.get(`${endpoint}/${fixture.artifactId}/reviews`);
      const review = await response.json() as { threads: Array<{ anchor: { version: 2; ranges: Array<{ blockId: string; start: number; end: number }>; revision: number } }> };
      expect(review.threads).toHaveLength(1);
      expect(review.threads[0].anchor).toEqual({ version: 2, ranges: [{ blockId: before.model.root[0], start: 1, end: 3 }], revision: before.revision });
      expect(await readModel(request, fixture.artifactId)).toEqual(before);
      await page.reload(); await page.getByRole("button", { name: "审阅", exact: true }).click();
      await expect(page.getByRole("complementary", { name: "文档审阅" })).toContainText("selected context comment");
      if (source === "插入栏") checkedControl("文档", "插入", "批注");
      if (source === "审阅栏") checkedControl("文档", "审阅", "新建批注");
    });
  }

  test("resolving a delayed font never redirects size keystrokes into the document", async ({ page, request }) => {
    const before = await readModel(request, fixture.artifactId);
    await openDocument(page, fixture.artifactId);
    await select(page, 1, 2, true);
    const font = await delayChineseFont(page);
    const dialog = page.getByRole("dialog", { name: "字体设置", exact: true });
    const size = dialog.getByRole("spinbutton", { name: "字号", exact: true });
    try {
      await openMenu(page, "字体设置");
      await dialog.getByRole("combobox", { name: "中文字体", exact: true }).click();
      await page.getByRole("option", { name: "思源黑体", exact: true }).click();
      await font.started;
      await expect(page.getByRole("listbox", { name: "中文字体", exact: true })).toHaveAttribute("aria-busy", "true");
      await expect(dialog.getByRole("button", { name: "确定", exact: true })).toBeDisabled();
      await size.focus();
      await expect(size).toBeFocused();
      await expect(page.getByRole("listbox",{name:"中文字体",exact:true})).toHaveCount(0);
      await dialog.getByLabel("加粗", { exact: true }).check();
      await expect(dialog.getByRole("button", { name: "确定", exact: true })).toBeDisabled();
      await size.focus();
    } finally { font.release(); }
    await expect(dialog.getByRole("combobox", { name: "中文字体", exact: true })).toContainText("思源黑体");
    await expect(size).toBeFocused();
    await page.keyboard.press("ControlOrMeta+a");
    await page.keyboard.type("24");
    await expect(size).toHaveValue("24");
    expect(await readModel(request, fixture.artifactId)).toEqual(before);
    await dialog.getByLabel("加粗", { exact: true }).check();
    await dialog.getByRole("button", { name: "确定", exact: true }).click();
    await expect(page.locator(".block-row__content strong")).toHaveText(["bc", "de"]);
    await expect.poll(async () => (await readModel(request, fixture.artifactId)).revision).toBe(before.revision + 1);
    const after = await readModel(request, fixture.artifactId);
    expect(after.model.blocks.map(block => block.content?.text)).toEqual(["abc", "def", "untouched"]);
    for (const block of after.model.blocks.slice(0, 2)) {
      expect(block.content?.runs.some(run => run.style.bold && run.style.fontSize === 24 &&
        run.style.fontFamily === '"Noto Sans SC", sans-serif')).toBe(true);
    }
    await page.getByRole("button", { name: "撤销", exact: true }).click();
    await expect.poll(async () => (await readModel(request, fixture.artifactId)).model).toEqual(before.model);
  });
});
