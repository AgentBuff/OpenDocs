import { expect, test, type APIRequestContext, type Page } from "@playwright/test";
import type { SnapshotEnvelope } from "@open-office/schema/artifact";
import { createDocumentFixture, deleteFixture, openDocument, waitForPersistedText } from "../support/fixtures.js";
import { seedTable } from "./table-fixture.js";

const root = "http://127.0.0.1:8788/api/artifacts/";
async function snapshot(request: APIRequestContext, id: string) {
  const response = await request.get(root + id + "/snapshot");
  expect(response.ok()).toBeTruthy();
  return ((await response.json()) as SnapshotEnvelope).artifact;
}

async function translateCopy(page: Page): Promise<string> {
  await page.getByRole("tab",{name:"效率工具",exact:true}).click();
  await page.locator(".doc-ribbon__card").getByRole("button",{name:"智能翻译",exact:true}).click();
  await page.getByLabel("源语言",{exact:true}).click();
  await page.getByRole("option",{name:"英语",exact:true}).click();
  await page.getByLabel("目标语言",{exact:true}).click();
  await page.getByRole("option",{name:"简体中文",exact:true}).click();
  const created = page.waitForResponse(r => r.url().endsWith("/copy") && r.request().method() === "POST");
  await page.getByRole("button",{name:"生成译文新文档"}).click();
  return (await (await created).json()).id;
}

async function mockTranslator(page: Page, translations: Map<string,string>) {
  const requests: string[] = [];
  await page.route("**/api/translate", async route => {
    const { text } = route.request().postDataJSON();
    requests.push(text);
    if (!translations.has(text)) return route.fulfill({json:{translatedText:"意外请求",detectedSourceLang:"en"}});
    await route.fulfill({json:{translatedText:translations.get(text),detectedSourceLang:"en"}});
  });
  return requests;
}

test("生成译文新文档按整句语序恢复短语格式，重开及撤销不改原文", async ({page, request}) => {
  const source = "A blue pencil is on the table.";
  const phrase = "blue pencil";
  const translations = new Map([[source,"桌子上有一支蓝色铅笔。"],[phrase,"蓝色铅笔"]]);
  const requests = await mockTranslator(page, translations);
  const file = await createDocumentFixture(request, "混合格式整句翻译");
  const read = () => snapshot(request, file.artifactId);
  let copy = "";
  try {
    await openDocument(page, file.artifactId);
    const body = page.locator(".block-row__content").first();
    await body.click();
    await page.keyboard.insertText(source);
    await waitForPersistedText(request, file.artifactId, source);
    await body.evaluate(el => {
      const text = document.createTreeWalker(el,NodeFilter.SHOW_TEXT).nextNode()!;
      getSelection()!.setBaseAndExtent(text,2,text,13);
    });
    await page.keyboard.press("ControlOrMeta+b");
    await expect(body.locator("strong")).toHaveText(phrase);
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    const before = await read();
    await body.click();
    copy = await translateCopy(page);
    await expect(body).toHaveText(translations.get(source)!);
    await expect(body.locator("strong")).toHaveText(translations.get(phrase)!);
    expect(requests.sort()).toEqual([source,phrase].sort());
    expect(await read()).toEqual(before);
    await page.reload();
    await expect(body.locator("strong")).toHaveText(translations.get(phrase)!);
    await page.getByRole("tab",{name:"开始",exact:true}).click();
    await page.locator(".doc-ribbon__card").getByRole("button",{name:"撤销",exact:true}).click();
    await expect(body).toHaveText(source);
    await expect(body.locator("strong")).toHaveText(phrase);
    expect(await read()).toEqual(before);
  } finally {
    if (copy) await request.delete(root + copy);
    await deleteFixture(request,file);
  }
});

test("翻译合并表格仅发送可见文字，保留隐藏内容、空单元格和样式，重开可整体撤销", async ({ page, request }) => {
  const text = [["Schedule", "Covered value"], ["", "Budget"]];
  const requests = await mockTranslator(page, new Map([["Schedule","时间表"],["Budget","预算"]]));
  const file = await createDocumentFixture(request, "合并表翻译");
  const readTable = async (id: string) => {
    const {payload, revision} = await snapshot(request, id);
    if (payload.kind !== "document") throw new Error("文档类型错误");
    const block = payload.data.blocks.find(b => b.id === "table")?.data;
    if (block?.type !== "table") throw new Error("表格不存在");
    return { table: block.data, revision };
  };
  let copy = "";
  try {
    await seedTable(request, file.artifactId, (r, c) => ({
      text: text[r][c],
      runs: r || c ? [] : [{start:0, end:8, style:{
        bold:true, italic:false, underline:false, strikethrough:false,
        fontFamily:null, fontSize:18, color:null, highlight:null, verticalAlign:null,
      }}],
    }));
    await openDocument(page, file.artifactId);
    const cells = page.locator('[data-block-id="table"] td');
    await cells.first().click();
    await cells.nth(1).click({modifiers:["Shift"]});
    await page.locator(".block-table__selection-toolbar").getByRole("button",{name:"合并单元格",exact:true}).click();
    await expect(cells).toHaveCount(3);
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    const before = await snapshot(request, file.artifactId);
    const {table} = await readTable(file.artifactId);
    expect(table.rows[0].cells[1].content.text).toBe("Covered value");
    await cells.last().click();
    copy = await translateCopy(page);
    await expect(cells.last()).toHaveText("预算");
    expect(requests.sort()).toEqual(["Budget","Schedule"]);
    const expected = structuredClone(table);
    expected.rows[0].cells[0].content.text = "时间表";
    expected.rows[0].cells[0].content.runs[0].end = 3;
    expected.rows[1].cells[1].content.text = "预算";
    const translated = await readTable(copy);
    expect(translated.table).toEqual(expected);
    await page.reload();
    await expect(cells.first()).toHaveAttribute("colspan","2");
    await expect(cells.first().locator("strong")).toHaveText("时间表");
    await page.getByRole("tab",{name:"开始",exact:true}).click();
    await page.locator(".doc-ribbon__card").getByRole("button",{name:"撤销",exact:true}).click();
    await expect.poll(() => readTable(copy)).toEqual({ table, revision: translated.revision + 1 });
    expect(await snapshot(request, file.artifactId)).toEqual(before);
  } finally {
    if (copy) await request.delete(root + copy);
    await deleteFixture(request,file);
  }
});
