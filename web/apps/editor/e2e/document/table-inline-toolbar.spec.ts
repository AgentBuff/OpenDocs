import { expect, test, type APIRequestContext, type Locator } from "@playwright/test";
import type { DocumentBlock, SnapshotEnvelope, TableBlock } from "@open-office/schema/artifact";
import { createDocumentFixture, deleteFixture, openDocument, type DocumentFixture } from "../support/fixtures.js";
import { delayChineseFont } from "../support/fontLoading.js";

const endpoint = "http://127.0.0.1:8788/api/artifacts";

async function readTable(request: APIRequestContext, id: string): Promise<TableBlock> {
  const response = await request.get(`${endpoint}/${id}/snapshot`);
  const value = await response.json() as SnapshotEnvelope;
  if (value.artifact.payload.kind !== "document") throw new Error("not a document");
  const data = value.artifact.payload.data.blocks.find((block) => block.id === "table")?.data;
  if (data?.type !== "table") throw new Error("missing table");
  return data.data;
}

async function seedTable(request: APIRequestContext, id: string) {
  const response = await request.get(`${endpoint}/${id}/snapshot`);
  const value = await response.json() as SnapshotEnvelope;
  if (value.artifact.payload.kind !== "document") throw new Error("not a document");
  const base = value.artifact.payload.data.blocks[0];
  const table: DocumentBlock = { ...base, id: "table", kind: { type: "table" }, content: null, data: { type: "table", data: {
    columns: ["c1", "c2"].map((id) => ({ id, width: null })),
    rows: ["r1", "r2"].map((id) => ({ id, height: null, cells: ["a", "b"].map((suffix) => ({ id: `${id}-${suffix}`, content: { text: id === "r1" ? "abcd" : "other", runs: [] } })) })), mergedRanges: [],
  } } };
  const transactionId = crypto.randomUUID();
  const result = await request.post(`${endpoint}/${id}/transactions`, {
    headers: { "if-match": `"${value.artifact.revision}"`, "x-transaction-id": transactionId },
    data: { protocolVersion: 1, artifactId: id, baseRevision: value.artifact.revision, transactionId, intentId: crypto.randomUUID(), actorId: "table-inline-fixture", origin: "local", commands: [{ commandId: crypto.randomUUID(), typeId: "document.insertBlock", payload: { type: "insertBlock", block: table, index: 1 } }] },
  });
  expect(result.ok(), await result.text()).toBeTruthy();
}

async function selectText(cell: Locator, start: number, end: number) {
  await cell.focus();
  await cell.evaluate((element, bounds) => {
    const text = document.createTreeWalker(element, NodeFilter.SHOW_TEXT).nextNode()!;
    const range = document.createRange(); range.setStart(text, bounds.start); range.setEnd(text, bounds.end);
    window.getSelection()?.removeAllRanges(); window.getSelection()?.addRange(range);
    document.dispatchEvent(new Event("selectionchange"));
  }, { start, end });
}

test.describe("Document top toolbar table formatting", () => {
  let fixture: DocumentFixture;
  test.beforeEach(async ({ request }) => { fixture = await createDocumentFixture(request, "E2E table top toolbar"); await seedTable(request, fixture.artifactId); });
  test.afterEach(async ({ request }) => { await deleteFixture(request, fixture); });

  test("formats only selected cell text, keeps its range, and undoes a color change in one action", async ({ page, request }) => {
    await openDocument(page, fixture.artifactId);
    const cell = page.locator('[data-block-id="table"] td').first();
    const toolbar = page.getByRole("toolbar", { name: "文档工具栏", exact: true });
    await selectText(cell, 1, 3);
    await toolbar.getByRole("button", { name: "加粗", exact: true }).click();
    await expect(cell.locator("strong")).toHaveText("bc");
    expect(await page.evaluate(() => window.getSelection()?.toString())).toBe("bc");
    await toolbar.getByRole("button", { name: "斜体", exact: true }).click();
    await expect(cell.locator("strong em, em strong")).toHaveText("bc");
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    await toolbar.getByRole("button", { name: "字体颜色", exact: true }).click();
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    const colored = (await readTable(request, fixture.artifactId)).rows[0].cells[0].content;
    expect(colored.runs.find((run) => run.start === 1)?.style.color).toBeTruthy();
    // Dropping the native text range must not turn CSS rgb/#hex normalization into a new edit.
    await cell.press("ArrowRight");
    await toolbar.getByRole("button", { name: "撤销", exact: true }).click();
    await expect.poll(async () => (await readTable(request, fixture.artifactId)).rows[0].cells[0].content.runs.filter((run) => run.style.color !== null)).toEqual([]);
    await expect(cell.locator("strong em, em strong")).toHaveText("bc");
    expect((await readTable(request, fixture.artifactId)).rows[0].cells[1].content.text).toBe("abcd");
  });

  test("formats a stable rectangle through consecutive top toolbar commands and preserves it", async ({ page, request }) => {
    await openDocument(page, fixture.artifactId);
    const cells = page.locator('[data-block-id="table"] td');
    const toolbar = page.getByRole("toolbar", { name: "文档工具栏", exact: true });
    await cells.nth(0).click(); await cells.nth(1).click({ modifiers: ["Shift"] });
    await expect(page.locator(".block-table__cell--selected")).toHaveCount(2);
    await toolbar.getByRole("button", { name: "加粗", exact: true }).click();
    await expect(cells.nth(0).locator("strong")).toHaveText("abcd");
    await expect(cells.nth(1).locator("strong")).toHaveText("abcd");
    await expect(toolbar.getByRole("button", { name: "加粗", exact: true })).toHaveAttribute("aria-pressed", "true");
    await toolbar.getByRole("combobox", { name: "字号", exact: true }).click();
    await page.getByRole("option", { name: "24", exact: true }).click();
    await toolbar.getByRole("button", { name: "文字高亮", exact: true }).click();
    await expect(page.locator(".block-table__cell--selected")).toHaveCount(2);
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    const table = await readTable(request, fixture.artifactId);
    for (const cell of table.rows[0].cells) expect(cell.content.runs[0].style).toMatchObject({ bold: true, fontSize: 24, highlight: "#fff2ac" });
    expect(table.rows[1].cells.every((cell) => cell.content.runs.length === 0)).toBe(true);
    await page.reload();
    await expect(cells.nth(0).locator("strong")).toHaveText("abcd");
    await expect(cells.nth(1).locator("strong")).toHaveText("abcd");
  });

  test("uses the same rectangle for superscript and clear formatting", async ({ page, request }) => {
    await openDocument(page, fixture.artifactId);
    const cells = page.locator('[data-block-id="table"] td');
    const toolbar = page.getByRole("toolbar", { name: "文档工具栏", exact: true });
    await cells.nth(0).click(); await cells.nth(1).click({ modifiers: ["Shift"] });
    await toolbar.getByRole("button", { name: "加粗", exact: true }).click();
    await toolbar.getByRole("button", { name: "上标", exact: true }).click();
    await expect(cells.nth(0).locator('span[style*="vertical-align: super"]')).toHaveText("abcd");
    await toolbar.getByRole("button", { name: "清除格式", exact: true }).click();
    await expect(cells.nth(0).locator("strong")).toHaveCount(0);
    await expect(cells.nth(1).locator('span[style*="vertical-align: super"]')).toHaveCount(0);
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    for (const cell of (await readTable(request, fixture.artifactId)).rows[0].cells) {
      expect(cell.content.runs[0].style).toMatchObject({ bold: false, verticalAlign: null, fontSize: null, color: null, highlight: null });
    }
  });

  test("keeps a collapsed cell caret as a typing preset and leaves existing text unchanged", async ({ page, request }) => {
    await openDocument(page, fixture.artifactId);
    const cell = page.locator('[data-block-id="table"] td').first();
    const toolbar = page.getByRole("toolbar", { name: "文档工具栏", exact: true });
    await cell.focus(); await cell.press("ControlOrMeta+ArrowRight");
    const before = await readTable(request, fixture.artifactId);
    await toolbar.getByRole("button", { name: "加粗", exact: true }).click();
    expect(await readTable(request, fixture.artifactId)).toEqual(before);
    await page.keyboard.type("X");
    await expect(cell).toHaveText("abcdX");
    await expect(cell.locator("strong")).toHaveText("X");
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    expect((await readTable(request, fixture.artifactId)).rows[0].cells[0].content.runs.map((run) => [run.start, run.end, run.style.bold])).toEqual([[0, 4, false], [4, 5, true]]);
  });

  test("restores a cell text range inside its own table when row and cell IDs are reused", async ({ page, request }) => {
    const response = await request.get(`${endpoint}/${fixture.artifactId}/snapshot`);
    const value = await response.json() as SnapshotEnvelope;
    if (value.artifact.payload.kind !== "document") throw new Error("not a document");
    const source = value.artifact.payload.data.blocks.find((block) => block.id === "table")!;
    const transactionId = crypto.randomUUID();
    const result = await request.post(`${endpoint}/${fixture.artifactId}/transactions`, {
      headers: { "if-match": `"${value.artifact.revision}"`, "x-transaction-id": transactionId },
      data: { protocolVersion: 1, artifactId: fixture.artifactId, baseRevision: value.artifact.revision, transactionId, intentId: crypto.randomUUID(), actorId: "table-inline-fixture", origin: "local", commands: [{ commandId: crypto.randomUUID(), typeId: "document.insertBlock", payload: { type: "insertBlock", block: { ...source, id: "second-table" }, index: 2 } }] },
    });
    expect(result.ok(), await result.text()).toBeTruthy();
    await openDocument(page, fixture.artifactId);
    const cell = page.locator('[data-block-id="second-table"] td').first();
    const toolbar = page.getByRole("toolbar", { name: "文档工具栏", exact: true });
    await selectText(cell, 1, 3);
    await toolbar.getByRole("button", { name: "加粗", exact: true }).click();
    await expect(cell.locator("strong")).toHaveText("bc");
    await toolbar.getByRole("button", { name: "斜体", exact: true }).click();
    await expect(cell.locator("strong em, em strong")).toHaveText("bc");
    await expect(page.locator('[data-block-id="table"] td strong, [data-block-id="table"] td em')).toHaveCount(0);
    expect(await page.evaluate(() => window.getSelection()?.toString())).toBe("bc");
  });

  for (const target of ["cell text", "rectangle", "cell caret"] as const) {
    test(`delayed font loading preserves the captured ${target} after search and Escape`, async ({ page, request }) => {
      await openDocument(page, fixture.artifactId);
      const cells = page.locator('[data-block-id="table"] td');
      const toolbar = page.getByRole("toolbar", { name: "文档工具栏", exact: true });
      const before = await readTable(request, fixture.artifactId);
      if (target === "rectangle") {
        await cells.nth(0).click(); await cells.nth(1).click({ modifiers: ["Shift"] });
      } else await selectText(cells.nth(0), 1, target === "cell text" ? 3 : 1);
      const font = await delayChineseFont(page);
      try {
        await toolbar.getByRole("combobox", { name: "字体", exact: true }).click();
        await page.getByRole("textbox", { name: "搜索字体", exact: true }).fill("思源黑体");
        await page.getByRole("option", { name: "思源黑体", exact: true }).click();
        await font.started;
        await expect(page.getByRole("listbox", { name: "字体", exact: true })).toHaveAttribute("aria-busy", "true");
        await page.keyboard.press("Escape");
        font.release();
        const stack = '\"Noto Sans SC\", sans-serif';
        if (target === "cell caret") {
          await expect(toolbar.getByRole("combobox", { name: "字体", exact: true })).toContainText("思源黑体");
          expect(await readTable(request, fixture.artifactId)).toEqual(before);
          await page.keyboard.type("X");
          await expect(cells.nth(0)).toHaveText("aXbcd");
          await expect.poll(async () => (await readTable(request, fixture.artifactId)).rows[0].cells[0].content.runs
            .filter(run => run.style.fontFamily === stack).map(run => [run.start, run.end])).toEqual([[1, 2]]);
          expect((await readTable(request, fixture.artifactId)).rows[1]).toEqual(before.rows[1]);
        } else {
          await expect.poll(async () => (await readTable(request, fixture.artifactId)).rows[0].cells[0].content.runs
            .filter(run => run.style.fontFamily === stack).map(run => [run.start, run.end])).toEqual(target === "cell text" ? [[1, 3]] : [[0, 4]]);
          const after = await readTable(request, fixture.artifactId);
          expect(after.rows[1]).toEqual(before.rows[1]);
          if (target === "cell text") expect(after.rows[0].cells[1]).toEqual(before.rows[0].cells[1]);
          else expect(after.rows[0].cells[1].content.runs[0].style.fontFamily).toBe(stack);
          await toolbar.getByRole("button", { name: "撤销", exact: true }).click();
          await expect.poll(() => readTable(request, fixture.artifactId)).toEqual(before);
        }
      } finally { font.release(); }
    });
  }
  test("empty rectangular formatting persists and later input inherits it after refresh", async ({ page, request }) => {
    await openDocument(page, fixture.artifactId);
    const cells = page.locator('[data-block-id="table"] td');
    await cells.nth(0).fill(""); await cells.nth(1).fill("");
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    await cells.nth(0).click(); await cells.nth(1).click({ modifiers: ["Shift"] });
    const toolbar = page.getByRole("toolbar", { name: "文档工具栏", exact: true });
    await toolbar.getByRole("button", { name: "加粗", exact: true }).click();
    await toolbar.getByRole("combobox", { name: "字号", exact: true }).click(); await page.getByRole("option", { name: "24", exact: true }).click();
    await expect.poll(async () => (await readTable(request, fixture.artifactId)).rows[0].cells.map(cell => cell.style?.defaultTextStyle?.fontSize)).toEqual([24, 24]);
    await page.reload(); await expect(cells.nth(0)).toHaveText(""); await expect(cells.nth(1)).toHaveText("");
    await cells.nth(0).fill("持久默认🙂");
    await expect.poll(async () => (await readTable(request, fixture.artifactId)).rows[0].cells[0].content.runs[0]?.style.bold).toBe(true);
    expect((await readTable(request, fixture.artifactId)).rows[0].cells[0].content.runs[0].style.fontSize).toBe(24);
    await page.reload(); await expect(cells.nth(0).locator("strong")).toHaveText("持久默认🙂");
    await cells.nth(1).evaluate(element => {
      element.focus(); element.dispatchEvent(new CompositionEvent("compositionstart", { bubbles: true }));
      element.textContent = "中文输入";
      element.dispatchEvent(new CompositionEvent("compositionend", { bubbles: true, data: "中文输入" }));
      element.dispatchEvent(new InputEvent("input", { bubbles: true, inputType: "insertCompositionText", data: "中文输入" }));
    });
    await expect.poll(async () => (await readTable(request, fixture.artifactId)).rows[0].cells[1].content.runs[0]?.style.bold).toBe(true);
    expect((await readTable(request, fixture.artifactId)).rows[0].cells[1].content.runs[0].style.fontSize).toBe(24);
  });

  test("table properties apply only changed fields to captured cells in one undoable transaction", async ({ page, request }) => {
    await openDocument(page, fixture.artifactId); const cells = page.locator('[data-block-id="table"] td');
    const before = await readTable(request, fixture.artifactId);
    await cells.nth(0).click(); await cells.nth(1).click({ modifiers: ["Shift"] });
    await cells.nth(0).click({ button: "right" }); await page.getByRole("menuitem", { name: "表格属性", exact: true }).click();
    const dialog = page.getByRole("dialog", { name: "表格属性", exact: true });
    await dialog.getByLabel("行高（px）").fill("64"); await dialog.getByLabel("列宽（px）").fill("180");
    await dialog.getByLabel("水平对齐").selectOption("center"); await dialog.getByLabel("垂直对齐").selectOption("middle");
    await dialog.getByLabel("边框范围").selectOption("outer"); await dialog.getByLabel("线宽（px）").fill("2");
    await dialog.getByRole("button", { name: "应用", exact: true }).click(); await expect(dialog).toHaveCount(0);
    await expect.poll(async () => (await readTable(request, fixture.artifactId)).rows[0].height).toBe(64);
    const updated = await readTable(request, fixture.artifactId);
    expect(updated.columns.map(column => column.width)).toEqual([180, 180]);
    expect(updated.rows[0].cells.map(cell => cell.style?.horizontalAlign)).toEqual(["center", "center"]);
    expect(updated.rows[0].cells.map(cell => cell.style?.verticalAlign)).toEqual(["middle", "middle"]);
    expect(updated.rows[1]).toEqual(before.rows[1]);
    expect(updated.rows[0].cells.map(cell => cell.content)).toEqual(before.rows[0].cells.map(cell => cell.content));
    await page.getByRole("toolbar", { name: "文档工具栏", exact: true }).getByRole("button", { name: "撤销", exact: true }).click();
    await expect.poll(() => readTable(request, fixture.artifactId)).toEqual(before);
  });

});
