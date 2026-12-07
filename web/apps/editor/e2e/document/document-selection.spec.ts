import { expect, test, type APIRequestContext, type Page } from "@playwright/test";
import type { DocumentCommand, SnapshotEnvelope } from "@open-office/schema/artifact";
import { createDocumentFixture, deleteFixture, openDocument, type DocumentFixture } from "../support/fixtures.js";

const endpoint = "http://127.0.0.1:8788/api/artifacts";
const texts = (page: Page) => page.locator(".block-row__content");
async function model(request: APIRequestContext, id: string) {
  const response = await request.get(`${endpoint}/${id}/snapshot`);
  expect(response.ok()).toBeTruthy();
  const snapshot = await response.json() as SnapshotEnvelope;
  if (snapshot.artifact.payload.kind !== "document") throw new Error("not document");
  return { data: snapshot.artifact.payload.data, revision: snapshot.artifact.revision };
}
async function seed(request: APIRequestContext, id: string, count = 2, withTable: boolean | "first" = false) {
  const current = await model(request, id);
  const first = current.data.blocks[0];
  const commands: DocumentCommand[] = [{ type: "replaceBlockText", blockId: first.id, content: { text: count === 2 ? "abc" : "Block 0", runs: [] } }];
  for (let index = 1; index < count; index++) commands.push({ type: "insertBlock", index, block: {
    ...first, id: `seed-${index}`, content: { text: count === 2 ? "def" : `Block ${index}`, runs: [] },
  } });
  if (withTable) commands.push({ type: "insertBlock", index: withTable === "first" ? 0 : 1, block: { ...first, id: "between-table", content: null, kind: { type: "table" }, data: { type: "table", data: { columns: [{ id: "column", width: null }], rows: [{ id: "row", height: null, cells: [{ id: "cell", content: { text: "table payload", runs: [] } }] }], mergedRanges: [] } } } });
  commands.push(...[withTable === "first" ? "between-table" : first.id, `seed-${count - 1}`].map((startBlockId, index): DocumentCommand => ({ type: "upsertSection", index, section: {
    id: `section-${index}`, startBlockId, pageSetup: null, header: index === 0 ? { default: { segments: [{ type: "text", content: { text: "Keep header", runs: [] } }] }, firstPage: null, evenPages: null } : null, footer: null, pageNumbering: null,
  } })), { type: "upsertNote", noteKind: "footnote", note: { id: "note", anchor: { blockId: first.id, rowId: null, cellId: null, start: 1, end: 2 }, content: [{ text: "Selected footnote", runs: [] }] } });
  const transactionId = crypto.randomUUID();
  const response = await request.post(`${endpoint}/${id}/transactions`, { headers: { "if-match": `"${current.revision}"`, "x-transaction-id": transactionId }, data: {
    protocolVersion: 1, artifactId: id, baseRevision: current.revision, transactionId, intentId: crypto.randomUUID(), actorId: "selection-fixture", origin: "local",
    commands: commands.map((payload) => ({ commandId: crypto.randomUUID(), typeId: `document.${payload.type}`, payload })),
  } });
  expect(response.ok(), await response.text()).toBeTruthy();
  return (await model(request, id)).data;
}
async function selectAcross(page: Page, start = 1, end = 1) {
  await texts(page).first().focus();
  await page.evaluate(({ start, end }) => {
    const roots = document.querySelectorAll(".block-row__content");
    const first = document.createTreeWalker(roots[0], NodeFilter.SHOW_TEXT).nextNode()!;
    const last = document.createTreeWalker(roots[roots.length - 1], NodeFilter.SHOW_TEXT).nextNode()!;
    const range = document.createRange(); range.setStart(first, start); range.setEnd(last, end);
    window.getSelection()?.removeAllRanges(); window.getSelection()?.addRange(range);
    document.dispatchEvent(new Event("selectionchange"));
  }, { start, end });
}
async function saved(page: Page) { await expect(page.locator(".editor__status")).toHaveText("所有更改已保存"); }
async function openSelectionContextMenu(page: Page) {
  const point = await page.evaluate(() => {
    const range = window.getSelection()?.getRangeAt(0);
    const rect = range && Array.from(range.getClientRects()).find((item) => item.width > 0 && item.height > 0);
    if (!rect) throw new Error("Expected a visible text selection");
    return { x: rect.x + rect.width / 2, y: rect.y + rect.height / 2 };
  });
  await page.mouse.click(point.x, point.y, { button: "right" });
}
async function paste(page: Page, html: string, plain = "") {
  await texts(page).first().evaluate((element, payload) => {
    const clipboardData = new DataTransfer(); clipboardData.setData("text/html", payload.html); clipboardData.setData("text/plain", payload.plain);
    element.dispatchEvent(new ClipboardEvent("paste", { bubbles: true, cancelable: true, clipboardData }));
  }, { html, plain });
}
async function compose(page: Page, type: "compositionstart" | "compositionend", data = "") {
  await texts(page).first().evaluate((element, value) => element.dispatchEvent(new CompositionEvent(value.type, { data: value.data, bubbles: true, cancelable: true })), { type, data });
}

test.describe("Document canonical selection and replacement", () => {
  let fixture: DocumentFixture;
  test.beforeEach(async ({ request }) => { fixture = await createDocumentFixture(request, "E2E complete selection"); });
  test.afterEach(async ({ request }) => { await deleteFixture(request, fixture); });

  test("whole-document delete also clears an object-first body and restores it with one undo", async ({ page, request }) => {
    const before = await seed(request, fixture.artifactId, 2, "first");
    await openDocument(page, fixture.artifactId);
    await texts(page).first().press("ControlOrMeta+a"); await page.keyboard.press("Delete");
    await expect(texts(page)).toHaveText([""]); await saved(page);
    const after = (await model(request, fixture.artifactId)).data;
    expect(after.root).toHaveLength(1);
    expect(after.blocks[0].kind.type).toBe("paragraph");
    expect(after.pageSemantics.sections).toEqual([{ ...before.pageSemantics.sections[0], startBlockId: after.root[0] }]);
    await page.keyboard.press("ControlOrMeta+z"); await saved(page);
    expect((await model(request, fixture.artifactId)).data).toEqual(before);
  });

  test("copies an unmounted document and deletes the same complete body with one undo", async ({ page, context, request }) => {
    await context.grantPermissions(["clipboard-read", "clipboard-write"]);
    const before = await seed(request, fixture.artifactId, 200);
    await openDocument(page, fixture.artifactId);
    expect(await page.locator("[data-block-id]").count()).toBeLessThan(80);
    await texts(page).first().press("ControlOrMeta+a");
    await expect(page.locator(".block-editor__stage")).toHaveAttribute("data-document-selected", "true");
    await page.keyboard.press("ControlOrMeta+c");
    await expect.poll(() => page.evaluate(() => navigator.clipboard.readText())).toContain("Block 199");
    expect(await page.evaluate(() => navigator.clipboard.readText())).toContain("Selected footnote");
    expect(await page.locator("[data-block-id]").count()).toBeLessThan(80);
    await page.keyboard.press("Backspace");
    await expect(texts(page)).toHaveText([""]);
    await saved(page);
    const cleared = (await model(request, fixture.artifactId)).data;
    expect(cleared.root).toHaveLength(1); expect(cleared.pageSemantics.footnotes).toEqual([]);
    expect(cleared.pageSemantics.sections).toEqual([before.pageSemantics.sections[0]]);
    await page.keyboard.press("ControlOrMeta+z"); await saved(page);
    expect((await model(request, fixture.artifactId)).data).toEqual(before);
    expect(await page.locator("[data-block-id]").count()).toBeLessThan(80);
  });

  test("full-document context copy and denied cut retain the same complete source", async ({ page, request }) => {
    const before = await seed(request, fixture.artifactId, 200);
    await openDocument(page, fixture.artifactId);
    await texts(page).first().press("ControlOrMeta+a");
    await expect(page.locator(".block-editor__stage")).toHaveAttribute("data-document-selected", "true");
    await page.evaluate(() => Object.defineProperty(navigator.clipboard, "write", { configurable: true, value: () => Promise.reject(new DOMException("Denied", "NotAllowedError")) }));
    await texts(page).first().click({ button: "right" });
    await expect(page.locator(".block-editor__stage")).toHaveAttribute("data-document-selected", "true");
    await page.getByRole("menuitem", { name: "剪切", exact: true }).click();
    await expect(page.getByRole("alert")).toContainText("原文已保留");
    expect((await model(request, fixture.artifactId)).data).toEqual(before);
    await expect(page.locator(".block-editor__stage")).toHaveAttribute("data-document-selected", "true");
    expect(await page.locator("[data-block-id]").count()).toBeLessThan(80);
  });

  test("real typing replaces a cross-section range through a table, and one undo restores it", async ({ page, request }) => {
    const before = await seed(request, fixture.artifactId, 2, true);
    await openDocument(page, fixture.artifactId);
    await selectAcross(page);
    await page.keyboard.type("X");
    await expect(texts(page)).toHaveText(["aXef"]); await expect(page.locator("table.block-table")).toHaveCount(0);
    await saved(page);
    const after = (await model(request, fixture.artifactId)).data;
    expect(after.root).toHaveLength(1); expect(after.pageSemantics.sections).toHaveLength(1);
    expect(after.pageSemantics.footnotes).toEqual([]);
    await page.keyboard.press("ControlOrMeta+z"); await saved(page);
    expect((await model(request, fixture.artifactId)).data).toEqual(before);
    await expect(page.locator(".block-table__cell")).toHaveText("table payload");
  });

  test("rich multiline paste replaces one cross-block range in a single transaction", async ({ page, request }) => {
    const before = await seed(request, fixture.artifactId);
    await openDocument(page, fixture.artifactId); await selectAcross(page, 1, 2);
    await paste(page, "<p><strong>X</strong></p><p><em>Y</em><br>Z</p>", "X\nY\nZ");
    await expect(texts(page)).toHaveText(["aX", "YZf"]);
    await expect(texts(page).first().locator("strong")).toHaveText("X");
    await expect(texts(page).last().locator("em")).toHaveText("Y");
    await saved(page);
    expect((await model(request, fixture.artifactId)).data.blocks.map((item) => item.content?.text)).toEqual(["aX", "Y\nZf"]);
    await page.keyboard.press("ControlOrMeta+z"); await saved(page);
    expect((await model(request, fixture.artifactId)).data).toEqual(before);
  });

  test("a soft break replaces a cross-block range without losing the suffix", async ({ page, request }) => {
    const before = await seed(request, fixture.artifactId);
    await openDocument(page, fixture.artifactId); await selectAcross(page);
    await page.keyboard.press("Shift+Enter"); await saved(page);
    const after = (await model(request, fixture.artifactId)).data;
    expect(after.root).toHaveLength(1); expect(after.blocks[0].content?.text).toBe("a\nef");
    await page.keyboard.press("ControlOrMeta+z"); await saved(page);
    expect((await model(request, fixture.artifactId)).data).toEqual(before);
  });

  for (const mode of ["keyboard", "context"] as const) {
    test(`${mode} cross-block cut copies canonical rich content through a table before one undoable deletion`, async ({ page, context, request }) => {
      await context.grantPermissions(["clipboard-read", "clipboard-write"]);
      const before = await seed(request, fixture.artifactId, 2, true);
      await openDocument(page, fixture.artifactId); await selectAcross(page);
      if (mode === "keyboard") await page.keyboard.press("ControlOrMeta+x");
      else {
        await openSelectionContextMenu(page);
        await page.getByRole("menuitem", { name: "复制", exact: true }).click();
        await expect.poll(() => page.evaluate(() => navigator.clipboard.readText())).toBe("bc\ntable payload\nd\n脚注：Selected footnote");
        const copiedHtml = await page.evaluate(async () => (await (await navigator.clipboard.read())[0].getType("text/html")).text());
        expect(copiedHtml).toContain("<table data-open-office-table=");
        expect((await model(request, fixture.artifactId)).data).toEqual(before);
        await selectAcross(page); await openSelectionContextMenu(page);
        await expect(page.getByRole("menuitem", { name: "剪切", exact: true })).toBeEnabled();
        await page.getByRole("menuitem", { name: "剪切", exact: true }).click();
      }
      await expect(texts(page)).toHaveText(["aef"]);
      expect(await page.evaluate(() => navigator.clipboard.readText())).toBe("bc\ntable payload\nd\n脚注：Selected footnote");
      const html = await page.evaluate(async () => (await (await navigator.clipboard.read())[0].getType("text/html")).text());
      expect(html).toContain("<table data-open-office-table="); expect(html).toContain("table payload");
      await saved(page);
      const after = (await model(request, fixture.artifactId)).data;
      expect(after.root).toHaveLength(1); expect(after.pageSemantics.sections).toHaveLength(1); expect(after.pageSemantics.footnotes).toEqual([]);
      await page.keyboard.press("ControlOrMeta+z"); await saved(page);
      expect((await model(request, fixture.artifactId)).data).toEqual(before);
      await page.reload(); await expect(page.locator(".block-table__cell")).toHaveText("table payload");
    });

    test(`${mode} cross-block cut retains source on clipboard denial and changes made while permission is pending`, async ({ page, request }) => {
      const before = await seed(request, fixture.artifactId, 2, true);
      await openDocument(page, fixture.artifactId); await selectAcross(page);
      await page.evaluate(() => Object.defineProperty(navigator.clipboard, "write", { configurable: true, value: () => Promise.reject(new DOMException("Denied", "NotAllowedError")) }));
      const cut = async () => {
        if (mode === "keyboard") await page.keyboard.press("ControlOrMeta+x");
        else { await openSelectionContextMenu(page); await page.getByRole("menuitem", { name: "剪切", exact: true }).click(); }
      };
      await cut(); await expect(page.getByRole("alert").first()).toContainText("原文已保留");
      expect((await model(request, fixture.artifactId)).data).toEqual(before);
      await page.keyboard.press("Escape"); await selectAcross(page);
      await page.evaluate(() => Object.defineProperty(navigator.clipboard, "write", { configurable: true, value: () => new Promise<void>((resolve) => { (window as unknown as { resolveCut: () => void }).resolveCut = resolve; }) }));
      await cut();
      await texts(page).first().fill("changed while awaiting clipboard");
      await page.evaluate(() => (window as unknown as { resolveCut: () => void }).resolveCut());
      await expect(texts(page)).toHaveText(["changed while awaiting clipboard", "def"]);
      await expect(page.locator(".block-table__cell")).toHaveText("table payload");
      await saved(page);
      const after = (await model(request, fixture.artifactId)).data;
      expect(after.root).toHaveLength(3); expect(after.blocks.find((block) => block.id === before.root[0])?.content?.text).toBe("changed while awaiting clipboard");
    });
  }

  test("IME previews without committing, cancellation preserves source, and confirmation is one replacement", async ({ page, request }) => {
    const before = await seed(request, fixture.artifactId);
    await openDocument(page, fixture.artifactId); await selectAcross(page);
    await compose(page, "compositionstart");
    await texts(page).first().evaluate((element) => { element.textContent = "a拼bc"; element.dispatchEvent(new InputEvent("input", { bubbles: true, inputType: "insertCompositionText", data: "拼", isComposing: true })); });
    expect((await model(request, fixture.artifactId)).data).toEqual(before);
    await compose(page, "compositionend");
    await expect(texts(page)).toHaveText(["abc", "def"]); await saved(page);
    expect((await model(request, fixture.artifactId)).data).toEqual(before);
    await selectAcross(page);
    await compose(page, "compositionstart");
    await texts(page).first().evaluate((element) => { element.textContent = "a拼bc"; element.dispatchEvent(new InputEvent("input", { bubbles: true, inputType: "insertCompositionText", data: "拼", isComposing: true })); });
    await compose(page, "compositionend", "拼");
    await expect(texts(page)).toHaveText(["a拼ef"]); await saved(page);
    await page.keyboard.press("ControlOrMeta+z"); await saved(page);
    expect((await model(request, fixture.artifactId)).data).toEqual(before);
  });

  test("full-document typing and multiline paste replace the same canonical selection", async ({ page, request }) => {
    const before = await seed(request, fixture.artifactId, 200);
    await openDocument(page, fixture.artifactId);
    await texts(page).first().press("ControlOrMeta+a"); await page.keyboard.type("new");
    await expect(texts(page)).toHaveText(["new"]); await saved(page);
    // The first key is one selection replacement; subsequent keys are native typing.
    await texts(page).first().press("ControlOrMeta+a");
    await paste(page, "<p><strong>one</strong></p><p>two</p>", "one\ntwo");
    await expect(texts(page)).toHaveText(["one", "two"]); await saved(page);
    await page.keyboard.press("ControlOrMeta+z"); await expect(texts(page)).toHaveText(["new"]);
    await saved(page); await page.reload(); await expect(texts(page)).toHaveText(["new"]);
    expect((await model(request, fixture.artifactId)).data.pageSemantics.sections).toEqual([before.pageSemantics.sections[0]]);
  });
});
