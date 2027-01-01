import { actorHeaders, actorSession, fixtureMember } from "../support/officeIdentity.js";
import { test, expect, type APIRequestContext, type Page } from "@playwright/test";
import type { DocumentCommand, SnapshotEnvelope } from "@open-office/schema/artifact";
import { createDocumentFixture, deleteFixture, openDocument, readArtifactRevision } from "../support/fixtures.js";
import { checkedControl, checkedGuard } from "../support/toolbarChecks.js";

const api = "http://127.0.0.1:8788/api/artifacts/";
const area = "页眉页脚设置";
const mark = (...names: string[]) => names.forEach(name => checkedControl("文档", area, name));
const panel = (page: Page) => page.getByRole("complementary", { name: "页眉页脚与注释" });
const control = (page: Page, name: string) => panel(page).getByRole("button", { name, exact: true });
const field = (page: Page, name: string) => panel(page).getByLabel(name, { exact: true });
const tab = (page: Page, name: string) => page.getByRole("tab", { name, exact: true }).click();
const ribbon = (page: Page, name: string) => page.locator(".doc-ribbon__card").getByRole("button", { name, exact: true });
async function menu(page: Page, label: string, action: string) {
  await tab(page, "页面");
  await ribbon(page, label).click();
  await page.getByRole("menuitem", { name: action, exact: true }).click();
}

async function read(request: APIRequestContext, id: string) {
  const { artifact } = await (await request.get(api + id + "/snapshot")).json() as SnapshotEnvelope;
  if (artifact.payload.kind !== "document") throw Error("文档类型不符");
  return { revision: artifact.revision, model: artifact.payload.data };
}

async function sample(request: APIRequestContext, id: string) {
  const { revision, model } = await read(request, id);
  const first = model.blocks[0];
  const commands: DocumentCommand[] = [
    { type: "replaceBlockText", blockId: first.id, content: { text: "Report 01", runs: [] } },
    ...Array.from({ length: 5 }, (_, i): DocumentCommand => ({
      type: "insertBlock", index: i + 1, block: { ...first, id: "para-" + (i + 2),
        presentation: { ...first.presentation, pageBreakBefore: i !== 2 },
        content: { text: "Report 0" + (i + 2), runs: [] } },
    })),
  ];
  const transactionId = crypto.randomUUID();
  const result = await request.post(api + id + "/transactions", {
    headers: { "If-Match": '"' + revision + '"', "x-transaction-id": transactionId },
    data: { protocolVersion: 1, transactionId, intentId: transactionId, artifactId: id, actorId: "band-fixture",
      baseRevision: revision, origin: "local",
      commands: commands.map(payload => ({ commandId: crypto.randomUUID(), typeId: "document." + payload.type, payload })) },
  });
  expect(result.ok(), await result.text()).toBeTruthy();
  return async (action: () => Promise<unknown>) => {
    const before = await readArtifactRevision(request, id);
    await action();
    await expect.poll(() => readArtifactRevision(request, id)).toBe(before + 1);
    return (await read(request, id)).model;
  };
}

test("首页、奇偶页、页码格式与分节独立保存，预览、打印、DOCX 回导一致", async ({ page, request, browserName }, info) => {
  const file = await createDocumentFixture(request, "分节版式");
  const id = file.artifactId;
  try {
    const commit = await sample(request, id);
    await openDocument(page, id);
    await page.locator(".block-row__content").first().click();
    await menu(page, "页眉页脚", "插入 / 编辑页眉");
    await expect(field(page, "页眉内容")).toBeFocused();
    checkedControl("文档", "页面 · 页眉页脚", "插入 / 编辑页眉");
    const before = await read(request, id);
    for (const name of ["首页", "偶数页", "应用到当前节", "重新载入", "从当前段分节", "合并到上一节"]) {
      await expect(control(page, name)).toBeDisabled();
      await control(page, name).evaluate(el => (el as HTMLButtonElement).click());
      expect(await read(request, id)).toEqual(before);
      checkedGuard("文档", area, name);
    }
    await field(page, "页眉内容").fill("PLAN ");
    await menu(page, "页眉页脚", "插入 / 编辑页脚");
    await expect(field(page, "页脚内容")).toBeFocused();
    await expect(field(page, "页眉内容")).toHaveValue("PLAN ");
    checkedControl("文档", "页面 · 页眉页脚", "插入 / 编辑页脚");
    await field(page, "页脚内容").fill("Sheet ");
    for (const name of ["页眉插入页码", "页眉总页数", "在页脚显示页码", "页脚总页数"]) await field(page, name).check();
    await menu(page, "页码", "设置页脚页码");
    await expect(field(page, "起始页码")).toBeFocused();
    checkedControl("文档", "页面 · 页码", "设置页脚页码");
    await field(page, "起始页码").fill("0");
    await expect(panel(page).getByRole("alert")).toContainText("整数");
    await expect(control(page, "应用到当前节")).toBeDisabled();
    await field(page, "起始页码").fill("3");
    for (const [format, expected] of [["decimal","3"], ["upperLetter","C"], ["lowerLetter","c"], ["lowerRoman","iii"], ["upperRoman","III"]]) {
      await field(page, "页码格式").selectOption(format);
      await expect(panel(page)).toContainText("本节起始编号 " + expected + "，");
    }
    await field(page, "首页不同").check();
    await field(page, "页眉内容").fill("OPEN ");
    await field(page, "页脚内容").fill("First ");
    await field(page, "奇偶页不同").check();
    await field(page, "页眉内容").fill("DATA ");
    await field(page, "页脚内容").fill("Even ");
    for (const [label, value] of [["首页", "OPEN "],["默认页","PLAN "],["偶数页","DATA "]]) {
      await control(page,label).click();
      await expect(field(page, "页眉内容")).toHaveValue(value);
    }
    await info.attach("bands-panel.png", { body: await page.screenshot(), contentType: "image/png" });
    const first = await commit(() => control(page, "应用到当前节").click());
    const one = first.pageSemantics.sections[0];
    expect(one.pageNumbering).toEqual({ startAt: 3, format: "upperRoman" });
    expect(one.header?.evenPages?.segments.map(s => s.type)).toEqual(["text","pageNumber","text","pageCount"]);
    await expect(page.locator(".block-editor__header").first()).toContainText("OPEN III");
    await page.locator('[data-block-id="para-4"] .block-row__content').click();
    const split = await commit(() => control(page, "从当前段分节").click());
    expect(split.pageSemantics.sections[1]).toEqual({ ...one, id: expect.any(String), startBlockId: "para-4", pageNumbering: null });
    expect(split.blocks).toEqual(first.blocks);
    await expect(field(page, "当前节")).toHaveValue("1");
    await field(page, "首页不同").uncheck();
    await field(page, "奇偶页不同").uncheck();
    await field(page, "页眉内容").fill("NEXT ");
    await field(page, "页脚内容").fill("Annex ");
    await field(page, "起始页码").fill("7");
    const saved = await commit(() => control(page, "应用到当前节").click());
    expect(saved.pageSemantics.sections[0]).toEqual(one);
    expect(saved.pageSemantics.sections[1]).toMatchObject({ header: { firstPage: null, evenPages: null },
      footer: { firstPage: null, evenPages: null }, pageNumbering: { startAt: 7, format: "decimal" } });
    await field(page, "当前节").selectOption("0");
    await expect(field(page, "页眉内容")).toHaveValue("PLAN ");
    await field(page, "页眉内容").fill("不应保存");
    await control(page, "重新载入").click();
    await expect(field(page, "页眉内容")).toHaveValue("PLAN ");
    await field(page, "当前节").selectOption("1");
    const merged = await commit(() => control(page, "合并到上一节").click());
    expect(merged).toEqual(first);
    await tab(page,"开始");
    expect(await commit(() => ribbon(page, "撤销").click())).toEqual(saved);
    expect(await commit(() => ribbon(page, "重做").click())).toEqual(first);
    expect(await commit(() => ribbon(page, "撤销").click())).toEqual(saved);
    await openDocument(page, id);
    const snapshot = await read(request,id);
    await tab(page, "视图");
    await ribbon(page, "分页视图").click();
    const live = page.locator(".editable-pages > div");
    await expect(live).toHaveCount(6);
    await menu(page, "页码", "预览分页页码");
    const preview = page.getByRole("dialog", { name: "分页预览" });
    const expected = [["OPEN III / 6", "First III / 6"],["DATA IV / 6", "Even IV / 6"],["PLAN V / 6", "Sheet V / 6"],
      ["NEXT 7 / 6", "Annex 7 / 6"],["NEXT 8 / 6", "Annex 8 / 6"],["NEXT 9 / 6", "Annex 9 / 6"]];
    for (const [i, labels] of expected.entries()) {
      await expect(preview.getByRole("status")).toHaveText("第 " + (i+1) + " / 6 页");
      const bands = preview.locator(".document-preview__paper .document-preview__band");
      await expect(bands).toHaveText(labels);
      await expect(live.nth(i).locator(".block-editor__header, .block-editor__footer")).toHaveText(labels);
      for (const band of await bands.all()) await expect(band).toHaveCSS("text-align", "center");
      if (i === 1) await info.attach("bands-preview.png", { body: await page.screenshot(), contentType: "image/png" });
      if (i < expected.length - 1) await preview.getByRole("button", { name: "下一页" }).click();
    }
    checkedControl("文档", "页面 · 页码", "预览分页页码");
    await page.evaluate(() => { window.print = () => { document.documentElement.dataset.printed = "yes"; }; });
    await preview.getByRole("button", { name: "打印 / 另存 PDF" }).click();
    await expect(page.locator("html")).toHaveAttribute("data-printed","yes");
    await page.emulateMedia({ media: "print" });
    const sheets = page.locator("#document-preview-print .document-preview__paper");
    await expect(sheets).toHaveCount(6);
    for (const [i, labels] of expected.entries()) {
      const bands = sheets.nth(i).locator(".document-preview__band");
      await expect(bands).toHaveText(labels);
      for (const band of await bands.all()) await expect(band).toHaveCSS("text-align", "center");
    }
    if (browserName === "chromium") await info.attach("bands.pdf", { body: await page.pdf({ preferCSSPageSize: true }), contentType: "application/pdf" });
    const download = await request.get(api + id + "/export/docx");
    expect(download.ok()).toBe(true);
    const part = { name: "bands.docx", mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document", buffer: await download.body() };
    await info.attach(part.name, { body: part.buffer, contentType: part.mimeType });
    const imported = await request.post(api + "import", { multipart: { file: part } });
    expect(imported.ok(),await imported.text()).toBe(true);
    const copy = (await imported.json()).id;
    try {
      const restored = (await read(request,copy)).model;
      expect(restored.pageSemantics.sections).toHaveLength(2);
      for (const [i,section] of restored.pageSemantics.sections.entries()) {
        const {header, footer, pageNumbering} = saved.pageSemantics.sections[i];
        expect(section).toMatchObject({header,footer,pageNumbering,startBlockId: restored.root[i*3]});
      }
      // Compare two section starts in external readers without modifying the original.
      await page.emulateMedia({ media: "screen" });
      await openDocument(page, copy);
      await menu(page, "页码", "设置页脚页码");
      await field(page, "当前节").selectOption("1");
      await field(page, "起始页码").fill("8");
      const prior = await readArtifactRevision(request, copy);
      await control(page, "应用到当前节").click();
      await expect.poll(() => readArtifactRevision(request, copy)).toBe(prior + 1);
      const even = await request.get(api + copy + "/export/docx");
      expect(even.ok()).toBe(true);
      await info.attach("bands-even.docx", { body: await even.body(), contentType: part.mimeType });
      await menu(page, "页码", "预览分页页码");
      await expect(preview.getByRole("status")).toHaveText("第 1 / 6 页");
      await page.evaluate(() => { window.print = () => { document.documentElement.dataset.printed = "yes"; }; });
      await preview.getByRole("button", { name: "打印 / 另存 PDF" }).click();
      await expect(page.locator("html")).toHaveAttribute("data-printed","yes");
      await page.emulateMedia({ media: "print" });
      await expect(sheets).toHaveCount(6);
      for (let i = 3; i < 6; i++) await expect(sheets.nth(i).locator(".document-preview__band"))
        .toHaveText(["NEXT " + (i+5) + " / 6", "Annex " + (i+5) + " / 6"]);
      if (browserName === "chromium") await info.attach("bands-even.pdf", { body: await page.pdf({ preferCSSPageSize: true }), contentType: "application/pdf" });
    } finally { await deleteFixture(request, { artifactId: copy, revision: 1 }); }
    expect(await read(request,id)).toEqual(snapshot);
    mark("当前节","从当前段分节","合并到上一节","首页不同","奇偶页不同","默认页","首页","偶数页","页眉内容","页脚内容",
      "页眉插入页码","页眉总页数","在页脚显示页码","页脚总页数","页码格式","起始页码","应用到当前节","重新载入");
  } finally { await deleteFixture(request,file); }
});

test("首次分节在一次事务中建立两个节，撤销恢复隐式单节", async ({ page, request }) => {
  const file = await createDocumentFixture(request, "隐式单节分节");
  const id = file.artifactId;
  try {
    const commit = await sample(request, id);
    const original = (await read(request, id)).model;
    expect(original.pageSemantics.sections).toEqual([]);
    await openDocument(page, id);
    await page.locator('[data-block-id="para-4"] .block-row__content').click();
    await menu(page, "页眉页脚", "插入 / 编辑页眉");
    const split = await commit(() => control(page, "从当前段分节").click());
    expect(split.pageSemantics.sections.map(s => s.startBlockId)).toEqual([original.root[0], "para-4"]);
    await tab(page, "开始");
    expect(await commit(() => ribbon(page, "撤销").click())).toEqual(original);
    expect(await commit(() => ribbon(page, "重做").click())).toEqual(split);
  } finally { await deleteFixture(request, file); }
});

test("另一位编辑者更新页眉后保留本地草稿，拦截过期提交并允许重新载入", async ({ page, browser, request }, info) => {
  const file = await createDocumentFixture(request, "双端页眉核对");
  const id = file.artifactId;
  const writer = await fixtureMember("writer-" + crypto.randomUUID());
  const other = await browser.newPage(actorSession(actorHeaders(writer)));
  try {
    expect((await request.put(api + id + "/collaborators/" + writer, { data: { role: "editor" } })).ok()).toBe(true);
    for (const who of [page, other]) {
      await openDocument(who, id);
      await menu(who, "页眉页脚", "插入 / 编辑页眉");
    }
    await field(page, "页眉内容").fill("未发布的草稿");
    await field(other, "页眉内容").fill("协作者已保存");
    await control(other, "应用到当前节").click();
    await expect(panel(page).getByRole("alert")).toContainText("草稿尚未保存");
    await expect(field(page, "页眉内容")).toHaveValue("未发布的草稿");
    const saved = await read(request,id);
    expect(saved.revision).toBe(file.revision + 1);
    const apply = control(page, "应用到当前节");
    await expect(apply).toBeDisabled();
    await apply.evaluate(el => (el as HTMLButtonElement).click());
    await info.attach("bands-conflict.png", { body: await page.screenshot(), contentType: "image/png" });
    await control(page, "重新载入").click();
    await expect(field(page, "页眉内容")).toHaveValue("协作者已保存");
    expect(await read(request,id)).toEqual(saved);
    await field(page, "页脚内容").fill("补充说明");
    await apply.click();
    await expect(other.locator(".block-editor__footer")).toContainText("补充说明");
    await expect(other.locator(".block-editor__header")).toContainText("协作者已保存");
    expect(await readArtifactRevision(request,id)).toBe(saved.revision + 1);
    checkedGuard("文档", area, "应用到当前节");
  } finally {
    await other.close();
    await deleteFixture(request, file);
  }
});
