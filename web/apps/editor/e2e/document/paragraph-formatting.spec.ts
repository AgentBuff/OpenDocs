import { actorHeaders, actorSession, fixtureMember } from "../support/officeIdentity.js";
import { select } from "../support/formattedDocument.js";
import quickStyles from "../../../../../shared/document-styles.json" with { type: "json" };
import { checkedControl } from "../support/toolbarChecks.js";
import { writeFile } from "node:fs/promises";
import { expect, test, type APIRequestContext, type Page } from "@playwright/test";
import type { DocumentCommand, SnapshotEnvelope } from "@open-office/schema/artifact";
import { createDocumentFixture, deleteFixture, openDocument } from "../support/fixtures.js";

const endpoint = "http://127.0.0.1:8788/api/artifacts";

async function model(request: APIRequestContext, id: string) {
  const response = await request.get(`${endpoint}/${id}/snapshot`);
  expect(response.ok()).toBeTruthy();
  const snapshot = await response.json() as SnapshotEnvelope;
  if (snapshot.artifact.payload.kind !== "document") throw new Error("not document");
  return { revision: snapshot.artifact.revision, model: snapshot.artifact.payload.data };
}

async function seed(request: APIRequestContext, id: string, mixed = false, count = 3) {
  const current = await model(request, id);
  const first = current.model.blocks[0];
  const commands: DocumentCommand[] = [
    { type: "replaceBlockText", blockId: first.id, content: { text: "first paragraph", runs: [] } },
    { type: "insertBlock", block: { ...first, id: "middle-empty", content: { text: "", runs: [] } }, index: 1 },
    { type: "insertBlock", block: { ...first, id: "last", content: { text: "last paragraph", runs: [] } }, index: 2 },
  ];
  if (mixed) commands.push(
    { type: "convertBlock", blockId: first.id, kind: { type: "heading", level: 2 } },
    { type: "setBlockPresentation", blockId: "middle-empty", patch: { list: { kind: "bullet", level: 2 } } },
    { type: "convertBlock", blockId: "last", kind: { type: "todo" } },
  );
  for (let index = 3; index < count; index++) commands.push({ type: "insertBlock", block: { ...first, id: `extra-${index}`, content: { text: `paragraph ${index}`, runs: [] } }, index });
  return seedCommands(request, id, commands);
}

async function seedCommands(request: APIRequestContext, id: string, commands: DocumentCommand[]) {
  const current = await model(request, id);
  const transactionId = crypto.randomUUID();
  const response = await request.post(`${endpoint}/${id}/transactions`, {
    headers: { "if-match": `"${current.revision}"`, "x-transaction-id": transactionId },
    data: { protocolVersion: 1, artifactId: id, baseRevision: current.revision, transactionId, intentId: crypto.randomUUID(), actorId: "paragraph-fixture", origin: "local", commands: commands.map(payload => ({ commandId: crypto.randomUUID(), typeId: `document.${payload.type}`, payload })) },
  });
  expect(response.ok(), await response.text()).toBeTruthy();
  return (await model(request, id)).model;
}

async function selectParagraphs(page: Page, lastOffset = 2) {
  await page.locator(".block-row__content").first().focus();
  await page.locator(".block-row__content").first().evaluate((element, lastOffset) => {
    const first = document.createTreeWalker(element, NodeFilter.SHOW_TEXT).nextNode()!;
    const lastRoot = document.querySelectorAll(".block-row__content")[2];
    const last = document.createTreeWalker(lastRoot, NodeFilter.SHOW_TEXT).nextNode()!;
    const range = document.createRange(); range.setStart(first, 1); range.setEnd(last, lastOffset);
    window.getSelection()?.removeAllRanges(); window.getSelection()?.addRange(range);
    document.dispatchEvent(new Event("selectionchange"));
  }, lastOffset);
}

test("cross-paragraph alignment includes empty paragraphs and one undo restores all", async ({ page, request }) => {
  const fixture = await createDocumentFixture(request, "E2E paragraph alignment");
  try {
    const before = await seed(request, fixture.artifactId);
    await openDocument(page, fixture.artifactId);
    await selectParagraphs(page);
    await page.getByRole("button", { name: "居中对齐", exact: true }).click();
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    expect((await model(request, fixture.artifactId)).model.blocks.map(block => block.presentation.align)).toEqual(["center", "center", "center"]);
    await page.getByRole("button", { name: "撤销", exact: true }).click();
    await expect.poll(async () => (await model(request, fixture.artifactId)).model).toEqual(before);
    await page.getByRole("button", { name: "重做", exact: true }).click();
    await expect.poll(async () => (await model(request, fixture.artifactId)).model.blocks.map(block => block.presentation.align)).toEqual(["center", "center", "center"]);
    await page.reload();
    await expect(page.locator(".block-row__content").first()).toHaveCSS("text-align", "center");
    check("居中对齐");
  } finally { await deleteFixture(request, fixture); }
});

for (const kind of ["list", "todo"] as const) {
  test(`mixed selected paragraphs become ${kind} with a single complete undo`, async ({ page, request }) => {
    const fixture = await createDocumentFixture(request, `E2E paragraph ${kind}`);
    try {
      const before = await seed(request, fixture.artifactId, true);
      await openDocument(page, fixture.artifactId);
      await selectParagraphs(page);
      await page.getByRole("button", { name: kind === "list" ? "编号列表" : "待办事项", exact: true }).click();
      await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
      const after = (await model(request, fixture.artifactId)).model;
      expect(after.blocks.map(block => block.kind.type)).toEqual(Array(3).fill(kind === "list" ? "paragraph" : "todo"));
      expect(after.blocks.map(block => block.presentation.list?.kind ?? null)).toEqual(Array(3).fill(kind === "list" ? "ordered" : null));
      expect(after.blocks.map(block => block.content)).toEqual(before.blocks.map(block => block.content));
      await page.getByRole("button", { name: "撤销", exact: true }).click();
      await expect.poll(async () => (await model(request, fixture.artifactId)).model).toEqual(before);
      await page.getByRole("button", { name: "重做", exact: true }).click();
      await expect.poll(async () => (await model(request, fixture.artifactId)).model).toEqual(after);
      await page.reload();
      await expect(page.locator(kind === "list" ? ".block-row__list-marker" : ".block-row--todo")).toHaveCount(3);
      check(kind === "list" ? "编号列表" : "待办事项");
    } finally { await deleteFixture(request, fixture); }
  });
}

test("a range ending at the next paragraph start leaves that paragraph unchanged", async ({ page, request }) => {
  const fixture = await createDocumentFixture(request, "E2E paragraph terminal edge");
  try {
    await seed(request, fixture.artifactId);
    await openDocument(page, fixture.artifactId);
    await selectParagraphs(page, 0);
    await page.getByRole("button", { name: "右对齐", exact: true }).click();
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    expect((await model(request, fixture.artifactId)).model.blocks.map(block => block.presentation.align)).toEqual(["right", "right", "justify"]);
    check("右对齐");
  } finally { await deleteFixture(request, fixture); }
});

test("consecutive list, alignment and todo actions retain the same cross-paragraph selection", async ({ page, request }) => {
  const fixture = await createDocumentFixture(request, "E2E consecutive paragraph formats");
  try {
    await seed(request, fixture.artifactId, true);
    await openDocument(page, fixture.artifactId);
    await selectParagraphs(page);
    for (const name of ["编号列表", "居中对齐", "待办事项"]) {
      await page.getByRole("button", { name, exact: true }).click();
      await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    }
    expect((await model(request, fixture.artifactId)).model.blocks.map(block => [block.kind.type, block.presentation.align, block.presentation.list])).toEqual(Array.from({ length: 3 }, () => ["todo", "center", null]));
    await page.getByRole("button", { name: "撤销", exact: true }).click();
    await expect.poll(async () => (await model(request, fixture.artifactId)).model.blocks.map(block => [block.kind.type, block.presentation.align, block.presentation.list?.kind])).toEqual(Array.from({ length: 3 }, () => ["paragraph", "center", "ordered"]));
  } finally { await deleteFixture(request, fixture); }
});

test("logical Select All formats unmounted paragraphs and restores them with one undo", async ({ page, request }) => {
  const fixture = await createDocumentFixture(request, "E2E whole document paragraph format");
  try {
    const before = await seed(request, fixture.artifactId, false, 250);
    await openDocument(page, fixture.artifactId);
    expect(await page.locator(".block-row__content").count()).toBeLessThan(250);
    await page.locator(".block-row__content").first().press("ControlOrMeta+a");
    await expect(page.locator(".block-editor__stage")).toHaveAttribute("data-document-selected", "true");
    await page.getByRole("button", { name: "居中对齐", exact: true }).click();
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    expect((await model(request, fixture.artifactId)).model.blocks.every(block => block.presentation.align === "center")).toBe(true);
    await page.getByRole("button", { name: "撤销", exact: true }).click();
    await expect.poll(async () => (await model(request, fixture.artifactId)).model).toEqual(before);
  } finally { await deleteFixture(request, fixture); }
});

const check = (label: string, area = "开始") => checkedControl("文档", area, label);
const tool = (page: Page, name: string) => page.getByRole("tabpanel", { name: "开始", exact: true }).getByRole("button", { name, exact: true });

async function commit(page: Page, request: APIRequestContext, id: string, action: () => Promise<unknown>) {
  const before = await model(request, id);
  await action();
  await expect.poll(async () => (await model(request, id)).revision).toBe(before.revision + 1);
  await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
  return (await model(request, id)).model.blocks;
}

const bulletOptions = [
  ["实心圆", undefined, "●"], ["空心圆", "circle", "○"], ["方块", "square", "■"], ["菱形", "diamond", "◆"],
  ["箭头", "arrow", "➢"], ["对勾", "check", "✓"], ["星形", "star", "★"], ["破折号", "dash", "—"],
] as const;
const orderedOptions = [
  ["数字加点", undefined, "1.", "2.", "3."], ["数字加右括号", "decimalParen", "1)", "2)", "3)"],
  ["括号数字", "decimalParentheses", "(1)", "(2)", "(3)"], ["中文数字加顿号", "chinese", "一、", "二、", "三、"],
  ["括号中文数字", "chineseParentheses", "（一）", "（二）", "（三）"], ["大写字母", "upperAlpha", "A.", "B.", "C."],
  ["小写字母", "lowerAlpha", "a.", "b.", "c."], ["带圈数字", "circled", "①", "②", "③"],
] as const;

for (const kind of ["bullet", "ordered"] as const) {
  const title = kind === "bullet" ? "项目符号库" : "数字编号库";
  const trigger = kind === "bullet" ? "项目符号更多选项" : "数字编号更多选项";
  test(title + "逐项切换，仅选区生效，保留空段、重开、撤销与重做", async ({ page, request }, info) => {
    test.setTimeout(60_000);
    const fixture = await createDocumentFixture(request, title);
    const id = fixture.artifactId;
    try {
      const initial = await seed(request, id, false, 5);
      await openDocument(page, id);
      const rows = page.locator(".block-row__content");
      const markers = page.locator(".block-row__list-marker");
      await rows.nth(4).click();
      await commit(page, request, id, () => tool(page, trigger).click().then(() => page.getByRole("menuitemradio", { name: kind === "bullet" ? "对勾" : "大写字母", exact: true }).click()));
      const outside = kind === "bullet" ? "✓" : "A.";
      await expect(markers).toHaveText([outside]);
      await selectParagraphs(page);
      const options = kind === "bullet" ? bulletOptions : orderedOptions;
      const menu = page.getByRole("menu", { name: title });
      for (const [label, marker, first, second, third] of options) {
        const result = await commit(page, request, id, async () => {
          await tool(page, trigger).click();
          await menu.getByRole("menuitemradio", { name: label, exact: true }).click();
        });
        expect(result.slice(0, 3).map(b => b.presentation.list)).toEqual(Array(3).fill({ kind, level: 0, ...(marker ? { marker } : {}) }));
        expect(result[3].presentation.list).toBeNull();
        expect(result.map(b => b.content)).toEqual(initial.blocks.map(b => b.content));
        await expect(markers).toHaveText([first, second ?? first, third ?? first, outside]);
        check(label, "开始 · " + title);
      }
      check(trigger);
      const before = await model(request, id);
      await tool(page, trigger).click();
      const current = menu.getByRole("menuitemradio", { checked: true });
      await expect(current).toHaveAccessibleName(options.at(-1)![0]);
      await expect(menu.locator("..")).not.toHaveCSS("background-color", "rgba(0, 0, 0, 0)");
      await menu.locator("..").screenshot({ path: info.outputPath(title + ".png") });
      await current.click();
      await expect(menu).toBeHidden();
      const button = kind === "bullet" ? "项目符号" : "编号列表";
      await commit(page, request, id, () => tool(page, button).click());
      await expect(markers).toHaveText([outside]);
      check(button);
      await commit(page, request, id, () => tool(page, "撤销").click());
      expect((await model(request, id)).model).toEqual(before.model);
      await commit(page, request, id, () => tool(page, "重做").click());
      await expect(markers).toHaveText([outside]);
      await commit(page, request, id, () => tool(page, "撤销").click());
      await page.reload();
      await expect(markers).toHaveText(kind === "bullet" ? ["—", "—", "—", outside] : ["①", "②", "③", outside]);
    } finally { await deleteFixture(request, fixture); }
  });
}

test("分级列表在缩进、回车、分页预览及 DOCX 往返后保持编号边界", async ({ page, request }, info) => {
  const fixture = await createDocumentFixture(request, "层级编号");
  const id = fixture.artifactId;
  try {
    await seed(request, id, false, 5);
    await openDocument(page, id);
    const markers = page.locator(".block-row__list-marker");
    const rows = page.locator(".block-row__content");
    const choose = (name: string) => commit(page, request, id, async () => {
      await tool(page, "数字编号更多选项").click();
      await page.getByRole("menuitemradio", { name, exact: true }).click();
    });
    await selectParagraphs(page);
    await choose("大写字母");
    await expect(markers).toHaveText(["A.", "B.", "C."]);
    await rows.nth(1).click();
    await page.keyboard.insertText("第二级");
    await expect.poll(async () => (await model(request, id)).model.blocks[1].content?.text).toBe("第二级");
    const indent = await commit(page, request, id, () => tool(page, "增加缩进").click());
    await expect(markers).toHaveText(["A.", "A.", "B."]);
    expect(indent[1].presentation).toMatchObject({ indentStart: 1, list: { level: 1, marker: "upperAlpha" } });
    await expect(page.locator(".block-row__body").nth(1)).toHaveCSS("margin-left", "24px");
    check("增加缩进");
    const outdent = await commit(page, request, id, () => tool(page, "减少缩进").click());
    await expect(markers).toHaveText(["A.", "B.", "C."]);
    expect(outdent[1].presentation).toMatchObject({ indentStart: 0, list: { level: 0, marker: "upperAlpha" } });
    check("减少缩进");
    await commit(page, request, id, () => tool(page, "撤销").click());
    await rows.nth(1).click();
    await choose("中文数字加顿号");
    await rows.nth(1).press("End");
    await commit(page, request, id, () => page.keyboard.press("Enter"));
    await expect(markers).toHaveText(["A.", "一、", "二、", "B."]);
    await page.keyboard.insertText("继续编号");
    await expect.poll(async () => (await model(request, id)).model.blocks.some(b => b.content?.text === "继续编号")).toBe(true);
    await rows.last().click();
    await choose("大写字母");
    await expect(markers).toHaveText(["A.", "一、", "二、", "B.", "A."]);
    await page.reload();
    await expect(markers).toHaveText(["A.", "一、", "二、", "B.", "A."]);
    await page.locator(".block-editor__page-body").first().screenshot({ path: info.outputPath("nested.png") });
    await page.getByRole("button", { name: "分页预览", exact: true }).click();
    const preview = page.getByRole("dialog", { name: "分页预览" });
    await expect(preview.locator(".document-preview__paper p")).toHaveText(["A. first paragraph", "一、 第二级", "二、 继续编号", "B. last paragraph", "paragraph 3", "A. paragraph 4"]);
    const html = await (await request.get(endpoint + "/" + id + "/export/html")).text();
    for (const value of ["A. first paragraph", "一、 第二级", "二、 继续编号", "B. last paragraph", "A. paragraph 4"]) expect(html).toContain(value);
    const buffer = await (await request.get(endpoint + "/" + id + "/export/docx")).body();
    await writeFile(info.outputPath("nested.docx"), buffer);
    const imported = await request.post(endpoint + "/import", { multipart: { file: { name: "nested.docx", mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document", buffer } } });
    expect(imported.ok(), await imported.text()).toBeTruthy();
    const copy = await imported.json() as { id: string };
    try {
      const copyModel = (await model(request, copy.id)).model;
      const lists = (m: typeof copyModel) => m.root.map(id => m.blocks.find(b => b.id === id)!.presentation.list);
      expect(lists(copyModel)).toEqual(lists((await model(request, id)).model));
      await openDocument(page, copy.id);
      await expect(markers).toHaveText(["A.", "一、", "二、", "B.", "A."]);
    } finally { await deleteFixture(request, { artifactId: copy.id, revision: 1 }); }
  } finally { await deleteFixture(request, fixture); }
});


test("行距菜单逐项生效，跨段增加间距时保留段落差值和独立对齐", async ({ page, request }, info) => {
  test.setTimeout(60_000);
  const fixture = await createDocumentFixture(request, "段落与行距");
  const id = fixture.artifactId;
  const act = (fn: () => Promise<unknown>) => commit(page, request, id, fn);
  const menu = page.getByRole("menu", { name: "行距", exact: true });
  const pick = async (label: string) => {
    await tool(page, "调整行距").click();
    await menu.getByRole("menuitem", { name: label, exact: true }).click();
  };
  try {
    await seed(request, id, false, 4);
    await openDocument(page, id);
    const rows = page.locator(".block-row__content");
    await rows.nth(1).click();
    await act(() => tool(page, "右对齐").click());
    await act(() => pick("段前增加间距"));
    await selectParagraphs(page);
    for (const value of [1.15, 1.3, 1.5, 1.75, 2, 2.5, 3, 1]) {
      const label = value + " 倍行距";
      const result = await act(() => pick(label));
      expect(result.map(b => b.presentation.lineHeight)).toEqual([value, value, value, 1]);
      for (const index of [0, 1, 2]) {
        const ratio = await rows.nth(index).evaluate(el => parseFloat(getComputedStyle(el).lineHeight) / parseFloat(getComputedStyle(el).fontSize));
        expect(ratio).toBeCloseTo(value, 2);
      }
      check(label, "开始 · 行距");
    }
    check("调整行距");
    for (const [label, key, css, expected] of [
      ["段前增加间距", "spacingBefore", "padding-top", [10, 16, 10, 4]],
      ["段后增加间距", "spacingAfter", "padding-bottom", [10, 10, 10, 4]],
    ] as const) {
      const result = await act(() => pick(label));
      expect(result.map(b => b.presentation[key])).toEqual(expected);
      await expect(page.locator(".block-row__body").nth(1)).toHaveCSS(css, expected[1] + "px");
      check(label, "开始 · 行距");
    }
    const dialog = page.getByRole("dialog", { name: "段落", exact: true });
    const before = await model(request, id);
    await pick("其他行距设置…");
    await dialog.getByRole("spinbutton", { name: "左侧" }).fill("2");
    await dialog.getByRole("button", { name: "取消", exact: true }).click();
    await expect(dialog).toBeHidden();
    expect(await model(request, id)).toEqual(before);
    check("其他行距设置…", "开始 · 行距");
    const after = await act(async () => {
      await tool(page, "段落设置").click();
      await dialog.getByRole("spinbutton", { name: "首行" }).fill("2");
      await dialog.getByLabel("右侧单位").selectOption("px");
      await dialog.getByRole("spinbutton", { name: "右侧" }).fill("24");
      await dialog.getByRole("tab", { name: "换行和分页" }).click();
      await dialog.getByRole("checkbox", { name: /段中不分页/ }).check();
      await dialog.screenshot({ path: info.outputPath("paragraph.png") });
      await dialog.getByRole("button", { name: "确定", exact: true }).click();
    });
    expect(after.map(b => b.presentation)).toEqual(before.model.blocks.map((b, i) =>
      i < 3 ? { ...b.presentation, firstLineIndent: 2, indentEnd: 1, keepLines: true } : b.presentation));
    await page.reload();
    await expect(rows.nth(1)).toHaveCSS("text-align", "right");
    await expect(page.locator(".block-row").nth(1)).toHaveCSS("break-inside", "avoid");
    await expect(page.locator(".block-row__body").nth(1)).toHaveCSS("margin-right", "24px");
    await act(() => tool(page, "撤销").click());
    expect((await model(request, id)).model).toEqual(before.model);
    check("段落设置");
  } finally { await deleteFixture(request, fixture); }
});

test("分散对齐、两端对齐和左对齐在多段间来回切换", async ({ page, request }) => {
  const fixture = await createDocumentFixture(request, "对齐方式");
  const id = fixture.artifactId;
  try {
    await seed(request, id, false, 4);
    await openDocument(page, id);
    await selectParagraphs(page);
    for (const [label, align, wordBreak] of [["分散对齐", "justify", true], ["两端对齐", "justify", false], ["左对齐", "left", false]] as const) {
      const result = await commit(page, request, id, () => tool(page, label).click());
      expect(result.map(b => [b.presentation.align, b.presentation.wordBreak])).toEqual([[align, wordBreak], [align, wordBreak], [align, wordBreak], ["justify", false]]);
      await expect(page.locator(".block-row__content").nth(2)).toHaveCSS("text-align", align);
      await expect(page.locator(".block-row__content").first()).toHaveCSS("text-align-last", wordBreak ? "justify" : "auto");
      check(label);
    }
  } finally { await deleteFixture(request, fixture); }
});

test("查看者实时看到局部编号切换和撤销，刷新后保留项目符号", async ({ page, request, browser }) => {
  const fixture = await createDocumentFixture(request, "协作列表");
  const id = fixture.artifactId;
  const viewer = await fixtureMember("reader-" + crypto.randomUUID());
  const reader = await browser.newPage(actorSession(actorHeaders(viewer)));
  try {
    await seed(request, id, false, 4);
    const share = await request.put(endpoint + "/" + id + "/collaborators/" + viewer, { data: { role: "viewer" } });
    expect(share.ok()).toBeTruthy();
    await openDocument(page, id);
    await reader.goto("/?doc=" + id + "&shared=1");
    const article = reader.getByRole("article", { name: "文档正文" });
    await expect(article).toContainText("first paragraph");
    await expect(reader.locator("[contenteditable=true]")).toHaveCount(0);
    await selectParagraphs(page);
    for (const [name, label, expected] of [
      ["项目符号更多选项", "星形", ["★ first paragraph", "★", "★ last paragraph", "paragraph 3"]],
      ["数字编号更多选项", "括号中文数字", ["（一） first paragraph", "（二）", "（三） last paragraph", "paragraph 3"]],
    ] as const) {
      await commit(page, request, id, async () => {
        await tool(page, name).click();
        await page.getByRole("menuitemradio", { name: label, exact: true }).click();
      });
      await expect(article.locator("p")).toHaveText([...expected]);
    }
    await commit(page, request, id, () => tool(page, "撤销").click());
    await expect(article.locator("p").first()).toHaveText("★ first paragraph");
    await reader.reload();
    await expect(article.locator("p").nth(2)).toHaveText("★ last paragraph");
  } finally { await reader.close(); await deleteFixture(request, fixture); }
});

const styleItems = [
  ["标题 1", "heading", 1], ["标题 2", "heading", 2], ["标题 3", "heading", 3],
  ["标题 4", "heading", 4], ["标题 5", "heading", 5], ["标题 6", "heading", 6],
  ["标题 7", "heading", 7], ["标题 8", "heading", 8], ["标题 9", "heading", 9],
  ["引用块", "quote"], ["高亮块", "callout"], ["待办事项", "todo"], ["正文", "paragraph"], ["代码块", "code"],
] as const;

for (const mode of ["快速样式", "更多段落样式", "样式窗格"] as const) {
  test(mode + "在正文选区逐项应用，保留选区外段落并可撤销", async ({ page, request }, info) => {
    test.setTimeout(90_000);
    if (mode === "快速样式") await page.setViewportSize({ width: 1920, height: 960 });
    const fixture = await createDocumentFixture(request, mode);
    const id = fixture.artifactId;
    const pane = page.getByRole("complementary", { name: "样式窗格" });
    try {
      const original = await seed(request, id, false, 4);
      await openDocument(page, id);
      await selectParagraphs(page);
      if (mode === "更多段落样式") {
        await page.setViewportSize({ width: 1280, height: 800 });
        await expect(page.getByRole("listbox", { name: "快速样式" }).getByRole("option")).toHaveCount(2);
      }
      if (mode === "样式窗格") {
        await tool(page, "样式窗格").click();
        await expect(pane).toBeVisible();
        await pane.screenshot({ path: info.outputPath("styles.png") });
      }
      const area = mode === "快速样式" ? "开始" : "开始 · " + mode;
      for (const [label, type, level] of styleItems) {
        if (mode === "快速样式" && label !== "正文" && !(level && level <= 5)) continue;
        const result = await commit(page, request, id, async () => {
          if (mode === "样式窗格") await pane.getByRole("button", { name: label, exact: true }).click();
          else if (mode === "更多段落样式") {
            await tool(page, "更多样式").click();
            await page.getByRole("menu", { name: mode }).getByRole("menuitem", { name: label, exact: true }).click();
          } else await page.getByRole("listbox", { name: mode }).getByRole("option", { name: label, exact: true }).click();
        });
        const kind = level ? { type, level } : { type };
        expect(result.map(b => b.kind)).toEqual([kind, kind, kind, { type: "paragraph" }]);
        expect(result.map(b => b.content)).toEqual(original.blocks.map(b => b.content));
        await expect(page.locator(".block-row--" + (level ? "heading-" + level : type))).toHaveCount(type === "paragraph" ? 4 : 3);
        check(label, area);
      }
      if (mode === "样式窗格") {
        await commit(page, request, id, () => tool(page, "撤销").click());
        const unified = await commit(page, request, id, () => pane.getByRole("button", { name: "一键统一正文排版" }).click());
        for (const b of unified) {
          expect(b.presentation.lineHeight).toBeCloseTo(1.65);
          expect(b.presentation.spacingAfter).toBe(6);
          if (b.content?.text) expect(b.content.runs[0].style.fontSize).toBe(11);
        }
        check("一键统一正文排版", area);
        const cleared = await commit(page, request, id, () => pane.getByRole("button", { name: "清除全文格式" }).click());
        for (const b of cleared) {
          if (b.content?.text) expect(b.content.runs.every(r => !r.style.fontSize && !r.style.fontFamily)).toBe(true);
          expect(b.presentation.lineHeight).toBeCloseTo(1.65);
          expect(b.presentation.spacingAfter).toBe(6);
        }
        check("清除全文格式", area);
        await pane.getByRole("button", { name: "关闭" }).click();
        await expect(pane).toBeHidden();
        check("关闭", area);
        check("样式窗格");
        await commit(page, request, id, () => tool(page, "撤销").click());
        expect((await model(request, id)).model.blocks).toEqual(unified);
      } else {
        await page.reload();
        await expect(page.locator(".block-row--paragraph")).toHaveCount(mode === "快速样式" ? 4 : 1);
        const undone = await commit(page, request, id, () => tool(page, "撤销").click());
        expect(undone.map(b => b.kind.type)).toEqual([...Array(3).fill(mode === "快速样式" ? "heading" : "paragraph"), "paragraph"]);
        if (mode === "更多段落样式") check("更多样式");
      }
    } finally { await deleteFixture(request, fixture); }
  });
}

test("引用块和高亮块连续点击恢复正文，列表转换与撤销成组提交", async ({ page, request }) => {
  const fixture = await createDocumentFixture(request, "切换段落类型");
  const id = fixture.artifactId;
  try {
    await seed(request, id, false, 4);
    await openDocument(page, id);
    await selectParagraphs(page);
    await commit(page, request, id, () => tool(page, "编号列表").click());
    for (const [label, kind] of [["引用块", "quote"], ["高亮块", "callout"]] as const) {
      const result = await commit(page, request, id, () => tool(page, label).click());
      expect(result.map(b => b.kind.type)).toEqual([kind, kind, kind, "paragraph"]);
      await expect(page.locator(".block-row__list-marker")).toHaveCount(0);
      await expect(page.locator(".block-row--" + kind)).toHaveCount(3);
      const cleared = await commit(page, request, id, () => tool(page, label).click());
      expect(cleared.every(b => b.kind.type === "paragraph")).toBe(true);
      check(label);
    }
    for (let i = 0; i < 4; i++) await commit(page, request, id, () => tool(page, "撤销").click());
    await expect(page.locator(".block-row__list-marker")).toHaveText(["1.", "2.", "3."]);
  } finally { await deleteFixture(request, fixture); }
});

for (const mode of ["更多段落样式", "样式窗格"] as const) {
  test(mode + "逐项应用十二种快速样式，保留链接、空段和选区外文字", async ({ page, request }, info) => {
    const fixture = await createDocumentFixture(request, mode + "命名样式");
    const id = fixture.artifactId;
    try {
      const seeded = await seed(request, id, false, 4);
      await seedCommands(request, id, [{ type: "patchInlineRange", blockId: seeded.blocks[0].id, range: { start: 1, end: 4 },
        patch: { bold: true, link: { type: "external", url: "https://example.com/" } } }]);
      await openDocument(page, id);
      const content = page.locator(".block-row__content");
      const pane = page.getByRole("complementary", { name: "样式窗格" });
      const menu = page.getByRole("menu", { name: "更多段落样式" });
      const apply = async (label: string) => {
        if (mode === "样式窗格") await pane.getByRole("button", { name: label, exact: true }).click();
        else {
          await tool(page, "更多样式").click();
          await expect(menu.getByRole("menuitem")).toHaveCount(26);
          if (label === "明显引用") {
            await expect(menu).toBeInViewport({ ratio: 1 });
            await info.attach("gallery.png", { body: await page.screenshot({ animations: "disabled" }), contentType: "image/png" });
          }
          await menu.getByRole("menuitem", { name: label, exact: true }).click();
        }
      };
      await selectParagraphs(page);
      const original = (await model(request, id)).model.blocks;
      if (mode === "样式窗格") await tool(page, "样式窗格").click();
      const character = /强调|要点|参考|书籍标题/;
      // Preserve the actual selection boundaries, the existing link and
      // unselected text, including the empty middle paragraph.
      for (const style of quickStyles.filter(item => character.test(item.label))) {
        await selectParagraphs(page);
        const blocks = await commit(page, request, id, () => apply(style.label));
        expect(blocks.map(b => b.presentation)).toEqual(original.map(b => b.presentation));
        expect(blocks.map(b => b.content?.text)).toEqual(original.map(b => b.content?.text));
        expect([blocks[1],blocks[3]]).toEqual([original[1],original[3]]);
        const at = (index:number, offset:number) => blocks[index].content!.runs.find(run => run.start<=offset && offset<run.end)?.style;
        const face = {bold:!!style.bold,italic:!!style.italic};
        for (const attrs of [at(0,1),at(0,14),at(2,0),at(2,1)]) {
          expect(attrs).toMatchObject(face);
          expect(attrs?.color?.toLowerCase()).toBe(style.color?.toLowerCase());
          expect(attrs?.fontCaps ?? null).toBe(style.smallCaps ? "smallCaps" : null);
          expect(attrs?.letterSpacing ?? 0).toBeCloseTo((style.spacingTwips ?? 0)/15, 5);
        }
        expect(at(0,1)?.link).toMatchObject({url:"https://example.com/"});
        for(const attrs of [at(0,0),at(2,2)]) expect(attrs?.bold || attrs?.italic || attrs?.fontCaps || attrs?.color).toBeFalsy();
        expect(await commit(page,request,id,()=>tool(page,"撤销").click())).toEqual(original);
        check(style.label, "开始 · " + mode);
      }
      await selectParagraphs(page);
      for (const style of quickStyles.filter(item => !character.test(item.label))) {
        const blocks = await commit(page, request, id, () => apply(style.label));
        expect(blocks.map(b => b.presentation.namedStyle?.name)).toEqual([style.id, style.id, style.id, undefined]);
        expect(blocks.map(b => b.content)).toEqual(original.map(b => b.content));
        expect(blocks[3]).toEqual(original[3]);
        if (mode === "样式窗格") await expect(pane.getByRole("button", { name: style.label, exact: true })).toHaveAttribute("aria-pressed", "true");
        if (style.size) expect(await content.first().evaluate(node => parseFloat(getComputedStyle(node).fontSize))).toBeCloseTo(style.size * 4 / 3, 3);
        if (style.bold) await expect(content.first()).toHaveCSS("font-weight", "700");
        if (style.italic) await expect(content.first()).toHaveCSS("font-style", "italic");
        if (style.smallCaps) await expect(content.first()).toHaveCSS("font-variant-caps", "small-caps");
        if (style.rule) await expect(content.first()).toHaveCSS("border-inline-start-width", "3px");
        if (style.color) await expect(content.first()).toHaveCSS("color", "rgb(" + style.color.slice(1).match(/../g)!.map(v => parseInt(v,16)).join(", ") + ")");
        check(style.label, "开始 · " + mode);
      }
      const styled = (await model(request, id)).model.blocks;
      const reset = await commit(page, request, id, () => apply("正文"));
      expect(reset).toEqual(original);
      expect(await commit(page, request, id, () => tool(page, "撤销").click())).toEqual(styled);
      expect(await commit(page, request, id, () => tool(page, "重做").click())).toEqual(reset);
    } finally { await deleteFixture(request, fixture); }
  });
}

test("九级标题和命名样式重开后按大纲筛选，Word 往返仍可换回正文", async ({ page, request }, info) => {
  const file = await createDocumentFixture(request, "九级标题和命名样式");
  const id = file.artifactId;
  try {
    const first = (await model(request, id)).model.blocks[0];
    const lines = [
      ["标题", "海岸线观察手册"], ["副标题", "城市自然研究组 · 冬季卷"],
      ["标题 7", "潮间带调查"], ["标题 8", "样方记录"], ["标题 9", "北岸样方"],
      ["明显引用", "退潮后，再沿同一条路线测量一次。"], ["书籍标题", "《潮汐与海岸》"],
    ];
    const commands: DocumentCommand[] = lines.map(([,text], index) => index
      ? { type: "insertBlock", index, block: { ...first, id: "sample-" + index, content: { text, runs: [] } } }
      : { type: "replaceBlockText", blockId: first.id, content: { text, runs: [] } });
    await seedCommands(request, id, commands);
    await openDocument(page, id);
    const body = page.locator(".block-row__content");
    await tool(page, "样式窗格").click();
    const pane = page.getByRole("complementary", { name: "样式窗格" });
    for (const [index, [label]] of lines.entries()) {
      await body.nth(index).click();
      if (label === "书籍标题") await select(body.nth(index),0,Array.from(lines[index][1]).length);
      await commit(page, request, id, () => pane.getByRole("button", { name: label, exact: true }).click());
    }
    await info.attach("styles.png", { body: await page.screenshot(), contentType: "image/png" });
    await page.reload();
    await expect(body.first()).toHaveCSS("font-size", "32px");
    const toc = await (await request.get(endpoint + "/" + id + "/toc")).json();
    expect(toc.data.items.map((item: { level: number }) => item.level)).toEqual([1,2,7,8,9]);
    await body.first().click();
    await page.getByRole("tab", { name: "引用", exact: true }).click();
    await page.getByRole("button", { name: "自定义目录", exact: true }).click();
    const dialog = page.getByRole("dialog", { name: "设置目录" });
    for (const level of [6,7,8,9]) {
      await dialog.getByLabel("显示级别").selectOption(String(level));
      await expect(dialog.getByLabel("目录预览")).toContainText((level - 4) + " 个标题");
    }
    await info.attach("styles-toc.png", { body: await page.screenshot(), contentType: "image/png" });
    await commit(page, request, id, () => dialog.getByRole("button", { name: "插入目录" }).click());
    await expect(page.locator(".block-toc__text")).toHaveText(lines.slice(0,5).map(([,text]) => text));
    const saved = (await model(request, id)).model;
    const download = await request.get(endpoint + "/" + id + "/export/docx");
    expect(download.ok()).toBe(true);
    const example = { name: "styles.docx", buffer: await download.body(), mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document" };
    await info.attach(example.name, { body: example.buffer, contentType: example.mimeType });
    const imported = await request.post(endpoint + "/import", { multipart: { file: example } });
    expect(imported.ok(), await imported.text()).toBeTruthy();
    const copy = (await imported.json()).id;
    try {
      const back = (await model(request, copy)).model;
      const outline = (doc: typeof saved) => doc.root.map(blockId => {
        const b = doc.blocks.find(block => block.id === blockId)!;
        return [b.kind, b.content?.text, b.kind.type === "paragraph" ? b.presentation.namedStyle?.name : null];
      });
      expect(outline(back)).toEqual(outline(saved));
      const book = back.blocks.find(block => block.content?.text === "《潮汐与海岸》")!;
      expect(book.content!.runs).toMatchObject([{start:0,end:7,style:{bold:true,italic:true}}]);
      await openDocument(page, copy);
      await expect(body.first()).toHaveCSS("font-size", "32px");
      await body.first().click();
      await commit(page, request, copy, () => page.getByRole("option", { name: "正文", exact: true }).click());
      await expect(body.first()).not.toHaveCSS("font-size", "32px");
      await expect(body.first()).toHaveText(lines[0][1]);
    } finally { await deleteFixture(request, { artifactId: copy, revision: 1 }); }
  } finally { await deleteFixture(request, file); }
});

test("全文复制粘贴还原九级标题、命名样式和空段且整批可撤销", async ({ page, request }) => {
  const file = await createDocumentFixture(request, "大纲剪贴板");
  const id = file.artifactId;
  try {
    const before = await seed(request, id);
    const first = before.blocks[0].id;
    await seedCommands(request, id, [
      { type: "setBlockPresentation", blockId: first, patch: { namedStyle: { name: "AgentBuffTitle" } } },
      { type: "convertBlock", blockId: "last", kind: { type: "heading", level: 9 } },
    ]);
    await openDocument(page, id);
    const body = page.locator(".block-row__content").first();
    await body.press("ControlOrMeta+a");
    const html = await body.evaluate(element => {
      const clipboardData = new DataTransfer();
      element.dispatchEvent(new ClipboardEvent("copy", { bubbles: true, cancelable: true, clipboardData }));
      return clipboardData.getData("text/html");
    });
    expect(html).toContain('aria-level="9"');
    expect(html).toContain('data-agentbuff-style="AgentBuffTitle"');
    await commit(page, request, id, () => page.keyboard.type("X"));
    await body.press("ControlOrMeta+a");
    const pasted = await commit(page, request, id, () => body.evaluate((element, html) => {
      const clipboardData = new DataTransfer();
      clipboardData.setData("text/html", html);
      element.dispatchEvent(new ClipboardEvent("paste", { bubbles: true, cancelable: true, clipboardData }));
    }, html));
    expect(pasted.map(b => b.content?.text)).toEqual(["first paragraph", "", "last paragraph"]);
    expect(pasted[0].presentation.namedStyle?.name).toBe("AgentBuffTitle");
    expect(pasted[2].kind).toEqual({ type: "heading", level: 9 });
    const undone = await commit(page, request, id, () => tool(page, "撤销").click());
    expect(undone.map(b => b.content?.text)).toEqual(["X"]);
  } finally { await deleteFixture(request, file); }
});
