import { expect, test, type APIRequestContext, type Page } from "@playwright/test";
import type { DocumentCommand, SnapshotEnvelope } from "@open-office/schema/artifact";
import { createDocumentFixture, deleteFixture, openDocument, type DocumentFixture } from "../support/fixtures.js";

const endpoint = "http://127.0.0.1:8788/api/artifacts";
const textBlocks = (page: Page) => page.locator(".block-row__content");

async function snapshot(request: APIRequestContext, id: string) {
  const response = await request.get(`${endpoint}/${id}/snapshot`);
  expect(response.ok()).toBeTruthy();
  const value = await response.json() as SnapshotEnvelope;
  if (value.artifact.payload.kind !== "document") throw new Error("not a document");
  return { revision: value.artifact.revision, model: value.artifact.payload.data };
}

async function seed(request: APIRequestContext, id: string, secondSection = false, text = "abcdef") {
  const current = await snapshot(request, id);
  const first = current.model.blocks.find((block) => block.id === current.model.root[0])!;
  const commands: DocumentCommand[] = [{ type: "replaceBlockText", blockId: first.id, content: { text, runs: [] } }];
  if (secondSection) commands.push(
    { type: "insertBlock", block: { ...first, id: "second-section-block", content: { text: "last", runs: [] } }, index: 1 },
    ...[first.id, "second-section-block"].map((startBlockId, index): DocumentCommand => ({ type: "upsertSection", index, section: { id: `section-${index}`, startBlockId, pageSetup: null, header: null, footer: null, pageNumbering: null } })),
  );
  const transactionId = crypto.randomUUID();
  const response = await request.post(`${endpoint}/${id}/transactions`, {
    headers: { "if-match": `"${current.revision}"`, "x-transaction-id": transactionId },
    data: { protocolVersion: 1, artifactId: id, baseRevision: current.revision, transactionId, intentId: crypto.randomUUID(), actorId: "input-fixture", origin: "local", commands: commands.map((payload) => ({ commandId: crypto.randomUUID(), typeId: `document.${payload.type}`, payload })) },
  });
  expect(response.ok(), await response.text()).toBeTruthy();
}

async function saved(page: Page) {
  await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
}

test.describe("Document real keyboard input and logical selection", () => {
  let fixture: DocumentFixture;
  test.beforeEach(async ({ request }) => { fixture = await createDocumentFixture(request, "E2E keyboard semantics"); });
  test.afterEach(async ({ request }) => { await deleteFixture(request, fixture); });

  test("splits at the caret, merges at both paragraph edges, and undoes each whole intent", async ({ page, request }) => {
    await seed(request, fixture.artifactId);
    await openDocument(page, fixture.artifactId);
    const first = textBlocks(page).first();
    await first.click();
    await first.press("Home");
    await page.keyboard.press("ArrowRight");
    await page.keyboard.press("ArrowRight");
    await page.keyboard.press("ArrowRight");
    await page.keyboard.press("Enter");
    await expect(textBlocks(page)).toHaveText(["abc", "def"]);
    await expect(textBlocks(page).last()).toBeFocused();
    await saved(page);
    await page.getByRole("button", { name: "撤销", exact: true }).click();
    await expect(textBlocks(page)).toHaveText(["abcdef"]);
    await page.getByRole("button", { name: "重做", exact: true }).click();
    await expect(textBlocks(page)).toHaveText(["abc", "def"]);
    await expect(textBlocks(page).last()).toHaveAttribute("contenteditable", "true");
    await textBlocks(page).last().press("Home");
    await page.keyboard.press("Backspace");
    await expect(textBlocks(page)).toHaveText(["abcdef"]);
    await saved(page);
    await page.getByRole("button", { name: "撤销", exact: true }).click();
    await expect(textBlocks(page)).toHaveText(["abc", "def"]);
    await expect(textBlocks(page).first()).toHaveAttribute("contenteditable", "true");
    // macOS End scrolls rather than moving the caret. This single-word line
    // has the same end boundary for the platform's word/line shortcut.
    await textBlocks(page).first().press("ControlOrMeta+ArrowRight");
    await page.keyboard.press("Delete");
    await expect(textBlocks(page)).toHaveText(["abcdef"]);
    await saved(page);
    expect((await snapshot(request, fixture.artifactId)).model.root).toHaveLength(1);
    await page.reload();
    await expect(textBlocks(page)).toHaveText(["abcdef"]);
  });

  test("Enter replaces selected text and immediate consecutive Enter targets the new paragraph", async ({ page, request }) => {
    await seed(request, fixture.artifactId);
    await openDocument(page, fixture.artifactId);
    await textBlocks(page).first().focus();
    await textBlocks(page).first().evaluate((element) => {
      const text = document.createTreeWalker(element, NodeFilter.SHOW_TEXT).nextNode()!;
      const range = document.createRange();
      range.setStart(text, 2); range.setEnd(text, 4);
      window.getSelection()?.removeAllRanges(); window.getSelection()?.addRange(range);
    });
    await page.keyboard.press("Enter");
    await page.keyboard.press("Enter");
    await expect(textBlocks(page)).toHaveText(["ab", "", "ef"]);
    await expect(textBlocks(page).last()).toBeFocused();
    await saved(page);
    await page.getByRole("button", { name: "撤销", exact: true }).click();
    await expect(textBlocks(page)).toHaveText(["ab", "ef"]);
    await page.getByRole("button", { name: "撤销", exact: true }).click();
    await expect(textBlocks(page)).toHaveText(["abcdef"]);
  });

  test("keeps a second-line selection through consecutive bold and italic commands and refresh", async ({ page, request }) => {
    await seed(request, fixture.artifactId, false, "a\nb");
    await openDocument(page, fixture.artifactId);
    await textBlocks(page).first().focus();
    await textBlocks(page).first().evaluate((element) => {
      const walker = document.createTreeWalker(element, NodeFilter.SHOW_TEXT);
      let text: Node | null;
      while ((text = walker.nextNode())) {
        if (text.textContent !== "b") continue;
        const range = document.createRange(); range.setStart(text, 0); range.setEnd(text, 1);
        window.getSelection()?.removeAllRanges(); window.getSelection()?.addRange(range);
        document.dispatchEvent(new Event("selectionchange"));
        return;
      }
      throw new Error("second line missing");
    });
    await page.getByRole("group", { name: "字体与文本格式" }).getByRole("button", { name: "加粗", exact: true }).click();
    await expect(textBlocks(page).first().locator("strong")).toHaveText("b");
    expect(await page.evaluate(() => window.getSelection()?.toString())).toBe("b");
    await page.getByRole("group", { name: "字体与文本格式" }).getByRole("button", { name: "斜体", exact: true }).click();
    await expect(textBlocks(page).first().locator("em")).toHaveText("b");
    expect(await page.evaluate(() => window.getSelection()?.toString())).toBe("b");
    await saved(page);
    await page.reload();
    await expect(textBlocks(page).first().locator("strong em, em strong")).toHaveText("b");
  });

  test("formats the second section and a cross-section range without mistaking one section for the document", async ({ page, request }) => {
    await seed(request, fixture.artifactId, true, "first");
    await openDocument(page, fixture.artifactId);
    await expect(page.locator(".block-editor__page")).toHaveCount(2);
    await textBlocks(page).last().press("Home");
    await page.keyboard.press("Shift+End");
    await page.getByRole("group", { name: "字体与文本格式" }).getByRole("button", { name: "加粗", exact: true }).click();
    await expect(textBlocks(page).last().locator("strong")).toHaveText("last");
    await textBlocks(page).first().evaluate((element) => {
      const firstText = document.createTreeWalker(element, NodeFilter.SHOW_TEXT).nextNode()!;
      const lastRoot = document.querySelectorAll(".block-row__content")[1];
      const lastText = document.createTreeWalker(lastRoot, NodeFilter.SHOW_TEXT).nextNode()!;
      const range = document.createRange(); range.setStart(firstText, 2); range.setEnd(lastText, 2);
      window.getSelection()?.removeAllRanges(); window.getSelection()?.addRange(range);
      document.dispatchEvent(new Event("selectionchange"));
    });
    await page.getByRole("group", { name: "字体与文本格式" }).getByRole("button", { name: "斜体", exact: true }).click();
    await expect(textBlocks(page).first().locator("em")).toHaveText("rst");
    await expect(textBlocks(page).last().locator("em")).toHaveText("la");
    await saved(page);
    await page.reload();
    await expect(textBlocks(page).first().locator("em")).toHaveText("rst");
    await expect(textBlocks(page).last().locator("em")).toHaveText("la");
    await textBlocks(page).last().press("ControlOrMeta+a");
    await expect(page.locator(".block-editor__stage")).toHaveAttribute("data-document-selected", "true");
    const copied = await page.locator(".block-editor__stage").evaluate((element) => {
      const clipboardData = new DataTransfer();
      element.dispatchEvent(new ClipboardEvent("copy", { bubbles: true, cancelable: true, clipboardData }));
      return clipboardData.getData("text/plain");
    });
    expect(copied).toContain("first"); expect(copied).toContain("last");
  });
});

test("加粗提交与下一帧之间的新跨节选区不被旧选择覆盖", async ({page,request}) => {
  const file = await createDocumentFixture(request, "跨节快速改选");
  try {
    await seed(request,file.artifactId,true,"first");
    await openDocument(page,file.artifactId);
    await expect(textBlocks(page)).toHaveCount(2);
    await textBlocks(page).last().press("Home");
    await page.keyboard.press("Shift+End");
    // React has committed the mark. Select immediately, before the next paint.
    await page.locator(".block-editor__stage").evaluate(stage => {
      const change = new MutationObserver(() => {
        const bold = stage.querySelector(".block-row__content strong");
        const end = bold && document.createTreeWalker(bold,NodeFilter.SHOW_TEXT).nextNode();
        if (!end) return;
        change.disconnect();
        const first = document.querySelector(".block-row__content")!;
        const start = document.createTreeWalker(first, NodeFilter.SHOW_TEXT).nextNode()!;
        const range = document.createRange();
        range.setStart(start,2);
        range.setEnd(end,2);
        getSelection()!.removeAllRanges();
        getSelection()!.addRange(range);
        document.dispatchEvent(new Event("selectionchange"));
      });
      change.observe(stage,{subtree:true,childList:true});
    });
    const toolbar = page.getByRole("group",{name:"字体与文本格式"});
    await toolbar.getByRole("button",{name:"加粗",exact:true}).click();
    await expect(textBlocks(page).last().locator("strong")).toHaveText("last");
    const selected = await page.evaluate(() => new Promise<string>(resolve => requestAnimationFrame(() =>
      requestAnimationFrame(() => resolve(getSelection()!.getRangeAt(0).toString().replace(/\s+/g,""))))));
    expect(selected).toBe("rstla");
    await toolbar.getByRole("button",{name:"斜体",exact:true}).click();
    await expect(textBlocks(page).first().locator("em")).toHaveText("rst");
    await expect(textBlocks(page).last().locator("em")).toHaveText("la");
    await saved(page);
    await page.reload();
    await expect(textBlocks(page).first().locator("em")).toHaveText("rst");
    await expect(textBlocks(page).last().locator("em")).toHaveText("la");
  } finally {
    await deleteFixture(request,file);
  }
});
