import { expect, test, type APIRequestContext, type Page } from "@playwright/test";
import type { SnapshotEnvelope, DocumentCommand } from "@open-office/schema/artifact";
import { createDocumentFixture, deleteFixture, openDocument, type DocumentFixture } from "../support/fixtures.js";
const endpoint = "http://127.0.0.1:8788/api/artifacts";
async function model(request: APIRequestContext, id: string) {
  const value = await (await request.get(`${endpoint}/${id}/snapshot`)).json() as SnapshotEnvelope;
  if (value.artifact.payload.kind !== "document") throw new Error("not document"); return { data: value.artifact.payload.data, revision: value.artifact.revision };
}
async function select(page: Page, first: string, last: string, start = 1, end = 2) {
  await page.locator(first).first().focus();
  await page.evaluate(({ first, last, start, end }) => {
    const a = document.createTreeWalker(document.querySelector(first)!, NodeFilter.SHOW_TEXT).nextNode()!;
    const b = document.createTreeWalker(document.querySelector(last)!, NodeFilter.SHOW_TEXT).nextNode()!;
    const range = document.createRange(); range.setStart(a, start); range.setEnd(b, end);
    window.getSelection()?.removeAllRanges(); window.getSelection()?.addRange(range); document.dispatchEvent(new Event("selectionchange"));
  }, { first, last, start, end });
}
test.describe("Mixed paragraph and table inline formatting", () => {
  let fixture: DocumentFixture;
  test.beforeEach(async ({ request }) => {
    fixture = await createDocumentFixture(request, "E2E mixed formatting"); const current = await model(request, fixture.artifactId); const base = current.data.blocks[0];
    const commands: DocumentCommand[] = [{ type: "replaceBlockText", blockId: base.id, content: { text: "before", runs: [] } }, { type: "insertBlock", index: 1, block: { ...base, id: "table", kind: { type: "table" }, content: null, data: { type: "table", data: { columns: [{ id: "c", width: null }], rows: [{ id: "r", height: null, cells: [{ id: "cell", content: { text: "cell text", runs: [] } }] }], mergedRanges: [] } } } }, { type: "insertBlock", index: 2, block: { ...base, id: "last", content: { text: "after", runs: [] } } }];
    const transactionId = crypto.randomUUID(); const result = await request.post(`${endpoint}/${fixture.artifactId}/transactions`, { headers: { "if-match": `"${current.revision}"`, "x-transaction-id": transactionId }, data: { protocolVersion: 1, artifactId: fixture.artifactId, baseRevision: current.revision, transactionId, intentId: crypto.randomUUID(), origin: "local", actorId: "mixed-fixture", commands: commands.map(payload => ({ commandId: crypto.randomUUID(), typeId: `document.${payload.type}`, payload })) } }); expect(result.ok(), await result.text()).toBeTruthy();
  });
  test.afterEach(async ({ request }) => deleteFixture(request, fixture));
  for (const direction of ["body-to-cell", "cell-to-body"] as const) test(`${direction} formats both partial endpoints and one undo restores them`, async ({ page, request }) => {
    await openDocument(page, fixture.artifactId);
    const body = ".block-row__content"; const cell = '[data-table-cell-id="cell"]'; const after = '[data-block-id="last"] .block-row__content';
    await select(page, direction === "body-to-cell" ? body : cell, direction === "body-to-cell" ? cell : after);
    // Selection.toString() in Chromium stops at the first editing host.
    // Check both range endpoints, including the selected cell address.
    const selected = () => page.evaluate(() => {
      const selection = getSelection();
      if (!selection?.rangeCount || selection.isCollapsed) return null;
      const range = selection.getRangeAt(0);
      const endpoint = (node: Node, offset: number) => {
        const host = (node instanceof Element ? node : node.parentElement)?.closest<HTMLElement>('[contenteditable="true"]');
        if (!host) return null;
        const prefix = document.createRange();
        prefix.selectNodeContents(host);
        prefix.setEnd(node, offset);
        return [host.closest<HTMLElement>("[data-block-id]")?.dataset.blockId, host.dataset.tableCellId ?? null, prefix.toString().length];
      };
      return [endpoint(range.startContainer, range.startOffset), endpoint(range.endContainer, range.endOffset)];
    });
    const first = await page.locator(body).first().evaluate(el => el.closest<HTMLElement>("[data-block-id]")!.dataset.blockId);
    const original = direction === "body-to-cell"
      ? [[first, null, 1], ["table", "cell", 2]]
      : [["table", "cell", 1], ["last", null, 2]];
    expect(await selected()).toEqual(original);
    const toolbar = page.getByRole("tabpanel", { name: "开始", exact: true }); await toolbar.getByRole("button", { name: "加粗", exact: true }).click();
    await expect(page.locator(direction === "body-to-cell" ? cell : after).locator("strong")).toHaveText(direction === "body-to-cell" ? "ce" : "af");
    await expect(page.locator(direction === "body-to-cell" ? body : cell).first().locator("strong")).toHaveText(direction === "body-to-cell" ? "efore" : "ell text");
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    await toolbar.getByRole("button", { name: "撤销", exact: true }).click();
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    expect((await model(request, fixture.artifactId)).data.blocks.filter(block => block.content).every(block => block.content!.runs.every(run => !run.style.bold))).toBe(true);
    await expect(page.locator(cell).locator("strong")).toHaveCount(0);
    await expect.poll(selected).toEqual(original);
  });
  for (const scope of ["cell","mixed","whole"] as const) test("书籍标题只格式化选中文字，单次撤销还原 · "+scope, async ({page,request})=>{
    const id = fixture.artifactId;
    await openDocument(page,id);
    const before = await model(request,id);
    const body = ".block-row__content";
    const cell = '[data-table-cell-id="cell"]';
    if (scope === "whole") await page.locator(body).first().press("ControlOrMeta+a");
    else await select(page,scope === "cell" ? cell : body,cell,1,3);
    const home = page.getByRole("tabpanel",{name:"开始",exact:true});
    await home.getByRole("button",{name:"更多样式",exact:true}).click();
    await page.getByRole("menu",{name:"更多段落样式"}).getByRole("menuitem",{name:"书籍标题",exact:true}).click();
    await expect(page.locator(cell).locator("strong em, em strong")).toHaveText(scope==="whole"?"cell text":scope==="cell"?"el":"cel");
    const selected = page.locator(body).locator("strong em, em strong");
    if (scope === "cell") await expect(selected).toHaveCount(0);
    else await expect(selected).toHaveText(scope === "whole"?["before","after"]:["efore"]);
    await expect.poll(async()=>(await model(request,id)).revision).toBe(before.revision+1);
    await home.getByRole("button",{name:"撤销",exact:true}).click();
    await expect.poll(async()=>(await model(request,id)).data).toEqual(before.data);
  });
  test("标题跨到表格应用强调，选中部分变斜体且整段退出大纲，一次撤销还原", async ({page, request}) => {
    const id = fixture.artifactId;
    await openDocument(page, id);
    const body = ".block-row__content";
    const cell = '[data-table-cell-id="cell"]';
    const home = page.getByRole("tabpanel", {name: "开始", exact: true});
    const apply = async (name: string) => {
      await home.getByRole("button", {name: "更多样式", exact: true}).click();
      await page.getByRole("menu", {name: "更多段落样式"}).getByRole("menuitem", {name, exact: true}).click();
    };
    await page.locator(body).first().click();
    await apply("标题 1");
    await expect.poll(async () => (await model(request, id)).data.blocks[0].kind).toEqual({type: "heading", level: 1});
    const heading = await model(request, id);
    await select(page, body, cell, 1, 3);
    await apply("强调");
    await expect(page.locator(cell).locator("em")).toHaveText("cel");
    await expect(page.locator(body).first().locator("em")).toHaveText("efore");
    await expect.poll(async () => (await model(request, id)).revision).toBe(heading.revision + 1);
    expect((await model(request, id)).data.blocks[0].kind).toEqual({type: "paragraph"});
    await home.getByRole("button", {name: "撤销", exact: true}).click();
    await expect.poll(async () => (await model(request,id)).data).toEqual(heading.data);
  });
  test("单元格光标处应用要点不改旧文字，输入后仅新增字符加粗", async ({page, request}) => {
    const id = fixture.artifactId;
    await openDocument(page, id);
    const cell = page.locator('[data-table-cell-id="cell"]');
    await cell.click();
    await cell.press("Home");
    await cell.press("ArrowRight");
    const before = await model(request, id);
    await page.getByRole("tabpanel", {name: "开始", exact: true})
      .getByRole("button", {name: "更多样式", exact: true}).click();
    await page.getByRole("menu", {name: "更多段落样式"})
      .getByRole("menuitem", {name: "要点", exact: true}).click();
    await expect(cell.locator("strong")).toHaveCount(0);
    expect(await model(request, id)).toEqual(before);
    await page.keyboard.type("Z");
    await expect(cell).toHaveText("cZell text");
    await expect(cell.locator("strong")).toHaveText("Z");
    await expect.poll(async () => (await model(request, id)).revision).toBe(before.revision + 1);
    await page.reload();
    await expect(cell.locator("strong")).toHaveText("Z");
  });
  test("whole-document formatting includes table cells and survives reload", async ({ page }) => {
    await openDocument(page, fixture.artifactId); await page.locator(".block-row__content").first().press("ControlOrMeta+a");
    await page.getByRole("tabpanel", { name: "开始", exact: true }).getByRole("button", { name: "加粗", exact: true }).click();
    await expect(page.locator('[data-table-cell-id="cell"] strong')).toHaveText("cell text");
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存"); await page.reload();
    await expect(page.locator('[data-table-cell-id="cell"] strong')).toHaveText("cell text");
  });
});
