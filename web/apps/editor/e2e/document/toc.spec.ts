import { actorHeaders, actorSession, fixtureMember } from "../support/officeIdentity.js";
import { expect, test, type APIRequestContext, type Page } from "@playwright/test";
import type { DocumentCommand, PageColumns, SnapshotEnvelope } from "@open-office/schema/artifact";
import { createDocumentFixture, deleteFixture, openDocument, readArtifactRevision } from "../support/fixtures.js";
import { checkedControl, checkedGuard } from "../support/toolbarChecks.js";

const base = "http://127.0.0.1:8788/api/artifacts/";
const mark = (...labels: string[]) => labels.forEach(label => checkedControl("文档", "引用 · 设置目录", label));
const ribbon = (page: Page, name: string) => page.locator(".doc-ribbon__card").getByRole("button", { name, exact: true });
const tab = (page: Page, name: string) => page.getByRole("tab", { name, exact: true }).click();

async function settings(page: Page) {
  await tab(page, "引用");
  const hasToc = await page.getByLabel("文档内嵌目录").count() > 0;
  await ribbon(page, hasToc ? "设置目录" : "自定义目录").click();
  const dialog = page.getByRole("dialog", { name: "设置目录" });
  await expect(dialog).toBeVisible();
  return dialog;
}

async function seed(request: APIRequestContext, id: string, columns: PageColumns = "single") {
  const snapshot = async () => {
    const { artifact } = (await (await request.get(base + id + "/snapshot")).json()) as SnapshotEnvelope;
    if (artifact.payload.kind !== "document") throw Error("需要文档");
    return { revision: artifact.revision, model: artifact.payload.data };
  };
  const { revision, model } = await snapshot();
  const first = model.blocks[0];
  const operations: DocumentCommand[] = [
    { type: "setPageAppearance", appearance: { columns, shading: "#FFFFFF", watermark: null } },
    { type: "replaceBlockText", blockId: first.id, content: { text: "城市观察报告", runs: [] } },
    ...["概述", "街区调研", "样本记录", "附录"].map((text, i): DocumentCommand => ({
      type: "insertBlock", index: i + 1, block: { ...first, id: "part-" + i,
        content: { text, runs: [] }, kind: { type: "heading", level: [1,2,3,1][i] },
        presentation: { ...first.presentation, pageBreakBefore: i === 1 } },
    })),
    { type: "upsertSection", index: 0, section: { id: "intro", startBlockId: first.id, pageSetup: null,
      header: null, footer: null, pageNumbering: { startAt: 4, format: "upperRoman" } } },
    { type: "upsertSection", index: 1, section: { id: "appendix", startBlockId: "part-3", pageSetup: null,
      header: null, footer: null, pageNumbering: { startAt: 8, format: "decimal" } } },
  ];
  const transactionId = crypto.randomUUID();
  const response = await request.post(base + id + "/transactions", {
    headers: { "If-Match": '"' + revision + '"', "x-transaction-id": transactionId },
    data: { protocolVersion: 1, transactionId, intentId: transactionId, artifactId: id, actorId: "toc-fixture",
      baseRevision: revision, origin: "local",
      commands: operations.map(payload => ({ commandId: crypto.randomUUID(), typeId: "document." + payload.type, payload })) },
  });
  expect(response.ok(), await response.text()).toBeTruthy();
  return snapshot;
}

for (const layout of ["single", "left"] as const) {
  test("目录筛选、重开、跨节页码、预览跳转与实际打印 " + layout, async ({ page, request, browserName }, info) => {
    const file = await createDocumentFixture(request, "目录打印 " + layout);
    try {
      const read = await seed(request, file.artifactId, layout);
      const before = await read();
      await openDocument(page, file.artifactId);
      await page.locator(".block-row__content").first().click();
      const dialog = await settings(page);
      const insert = dialog.getByRole("button", { name: "插入目录" });
      const title = dialog.getByLabel("目录标题");
      await title.fill(" ");
      await expect(insert).toBeDisabled();
      await insert.evaluate(el => (el as HTMLButtonElement).click());
      expect(await read()).toEqual(before);
      await title.fill("章节索引");
      const choices = dialog.getByLabel("显示级别");
      for (const n of [9,8,7,6,5,4,3,1,2]) {
        await choices.selectOption(String(n));
        await expect(dialog.getByLabel("目录预览")).toContainText([0,2,3,4,4,4,4,4,4,4][n] + " 个标题");
      }
      await dialog.getByLabel("按级别缩进").uncheck();
      await dialog.getByLabel("目录字体").selectOption("Arial");
      await dialog.getByLabel("前导符").selectOption("dashed");
      mark("目录字体","前导符");
      await expect(dialog.getByText("街区调研", { exact: true })).toHaveCSS("padding-inline-start", "0px");
      if (layout === "single") await info.attach("toc-dialog.png", { body: await page.screenshot(), contentType: "image/png" });
      await insert.click();
      await expect.poll(async () => (await read()).revision).toBe(before.revision + 1);
      const stored = await read();
      expect(stored.model.blocks.find(b => b.id === stored.model.root[1])?.data).toMatchObject({ data: { typeId: "oo.toc",
        raw: { title: "章节索引", font: "Arial", leader: "dashed", maxLevel: 2, indent: false, showPageNumbers: true } } });
      const docx = await request.get(base + file.artifactId + "/export/docx");
      expect(docx.ok()).toBe(true);
      const download = { name: "toc-" + layout + ".docx", buffer: await docx.body(),
        mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document" };
      await info.attach(download.name, { body: download.buffer, contentType: download.mimeType });
      const imported = await request.post(base + "import", { multipart: { file: download } });
      expect(imported.ok(), await imported.text()).toBeTruthy();
      const { id } = await imported.json();
      try {
        const { artifact } = (await (await request.get(base + id + "/snapshot")).json()) as SnapshotEnvelope;
        if (artifact.payload.kind !== "document") throw Error("导入结果应为在线文档");
        const restored = artifact.payload.data;
        expect(restored.root).toHaveLength(stored.model.root.length);
        expect(restored.blocks[1].data).toEqual(stored.model.blocks.find(b => b.id === stored.model.root[1])?.data);
        expect(restored.pageSemantics.sections.map(section => [restored.root.indexOf(section.startBlockId), section.pageNumbering]))
          .toEqual([[0, { startAt: 4, format: "upperRoman" }], [5, { startAt: 8, format: "decimal" }]]);
      } finally { await deleteFixture(request, { artifactId: id, revision: 1 }); }
      await openDocument(page, file.artifactId);
      const toc = page.getByLabel("文档内嵌目录");
      await expect(toc.locator(".block-toc__text")).toHaveText(["概述", "街区调研", "附录"]);
      await expect(toc).toContainText("章节索引");
      await expect(toc.locator(".block-toc__link").first()).toHaveCSS("font-family", "Arial");
      await expect(toc.locator("li").nth(1)).toHaveCSS("padding-left", "0px");
      mark("目录标题", "显示级别", "按级别缩进", "插入目录");
      checkedGuard("文档", "引用 · 设置目录", "插入目录");
      await tab(page, "引用");
      await ribbon(page, "更新目录").click();
      await expect(page.getByText("已刷新文档目录（共 3 个标题）")).toBeVisible();
      await tab(page, "视图");
      await ribbon(page, "分页预览").click();
      const preview = page.getByRole("dialog", { name: "分页预览" });
      const paper = preview.locator(".document-preview__paper");
      const status = preview.getByRole("status");
      await expect(status).toHaveText("第 1 / 3 页");
      await expect(paper.locator("[data-toc-target] span:nth-child(2)").first()).toHaveCSS("border-bottom-style", "dashed");
      await expect(paper.locator("[data-toc-number]")).toHaveText(["IV", "V", "8"]);
      if (layout === "single") await info.attach("toc-preview.png", { body: await page.screenshot(), contentType: "image/png" });
      await paper.locator('[data-toc-target="part-1"] [data-toc-number]').click();
      await expect(status).toHaveText("第 2 / 3 页");
      await expect(paper.locator('[data-block-id="part-1"]')).toBeInViewport();
      await preview.getByRole("button", { name: "上一页" }).click();
      await paper.getByRole("link", { name: /附录/ }).press("Enter");
      await expect(status).toHaveText("第 3 / 3 页");
      await expect(paper.locator('[data-block-id="part-3"]')).toBeInViewport();
      await expect(paper.locator('[data-block-id="part-3"]')).toHaveText("附录");
      await page.evaluate(() => { window.print = () => { document.documentElement.dataset.printed = "yes"; }; });
      await preview.getByRole("button", { name: "打印 / 另存 PDF" }).click();
      await expect(page.locator("html")).toHaveAttribute("data-printed", "yes");
      await page.emulateMedia({ media: "print" });
      const sheets = page.locator("#document-preview-print .document-preview__paper");
      await expect(sheets).toHaveCount(3);
      await expect(sheets.nth(2).locator('[data-block-id="part-3"]')).toHaveText(["附录"]);
      await expect(sheets.first().locator("[data-toc-number]")).toHaveText(["IV", "V", "8"]);
      for (const [i, id] of ["part-0","part-1","part-3"].entries()) {
        await expect(sheets.nth(i).locator("#toc-heading-" + id)).toHaveCount(1);
        await expect(sheets.first().locator('a[href="#toc-heading-' + id + '"]')).toHaveCount(1);
      }
      if (browserName === "chromium") await info.attach("toc-" + layout + ".pdf", {
        body: await page.pdf({ printBackground: true, preferCSSPageSize: true }), contentType: "application/pdf",
      });
      expect(await read()).toEqual(stored);
    } finally { await deleteFixture(request, file); }
  });
}

test("修改目录、撤销和重做，标题改名与升降级后即时刷新，各目录设置独立", async ({ request, page }) => {
  const file = await createDocumentFixture(request, "目录联动");
  try {
    const read = await seed(request, file.artifactId);
    await openDocument(page, file.artifactId);
    const commit = async (act: () => Promise<unknown>) => {
      const before = await read();
      await act();
      await expect.poll(async () => (await read()).revision).toBe(before.revision + 1);
      return (await read()).model;
    };
    await page.locator(".block-row__content").first().click();
    await tab(page, "引用");
    const initial = await commit(() => ribbon(page, "目录").click());
    const toc = page.getByLabel("文档内嵌目录").first();
    await expect(toc.locator("li")).toHaveCount(4);
    const dialog = await settings(page);
    await dialog.getByLabel("目录标题").fill("主目录");
    await dialog.getByLabel("显示级别").selectOption("1");
    await dialog.getByLabel("分页和打印时显示页码").uncheck();
    const configured = await commit(() => dialog.getByRole("button", { name: "应用" }).click());
    await expect(toc.locator(".block-toc__text")).toHaveText(["概述", "附录"]);
    await tab(page, "开始");
    expect(await commit(() => ribbon(page, "撤销").click())).toEqual(initial);
    await expect(toc.locator("li")).toHaveCount(4);
    expect(await commit(() => ribbon(page, "重做").click())).toEqual(configured);
    await expect(toc.locator("li")).toHaveCount(2);
    const heading = page.locator('[data-block-id="part-1"] .block-row__content');
    await heading.click();
    const changeLevel = async (n: number) => {
      const label = { name: "标题 " + n, exact: true };
      const gallery = page.getByRole("listbox", { name: "快速样式" });
      const option = gallery.getByRole("option", label);
      if (await option.isVisible()) return option.click();
      await gallery.getByRole("button", { name: "更多样式" }).click();
      await page.getByRole("menu", { name: "更多段落样式" }).getByRole("menuitem", label).click();
    };
    await commit(() => changeLevel(1));
    await expect(toc.locator(".block-toc__text")).toHaveText(["概述","街区调研","附录"]);
    await commit(() => heading.fill("历史街区调研"));
    await expect(toc).toContainText("历史街区调研");
    await commit(() => changeLevel(2));
    await expect(toc.locator(".block-toc__text")).toHaveText(["概述","附录"]);
    await expect(page.getByLabel("文档目录", { exact: true })).toContainText("历史街区调研");
    await tab(page, "视图");
    await ribbon(page, "分页预览").click();
    const preview = page.getByRole("dialog", { name: "分页预览" });
    await expect(preview.locator(".document-preview__paper [data-toc-target]")).toHaveCount(2);
    await expect(preview.locator("[data-toc-number]")).toHaveCount(0);
    await preview.getByRole("button", { name: "关闭" }).click();
    mark("分页和打印时显示页码", "应用");
    await heading.click();
    await tab(page, "引用");
    await commit(() => ribbon(page, "目录").click());
    const second = page.getByLabel("文档内嵌目录").nth(1);
    await second.locator(".block-toc__title").click();
    const other = await settings(page);
    await expect(other.getByLabel("目录标题")).toHaveValue("文档目录");
    await other.getByLabel("目录标题").fill("详细目录");
    await commit(() => other.getByRole("button", { name: "应用" }).click());
    await expect(toc).toContainText("主目录");
    await expect(second).toContainText("详细目录");
    await expect(second.locator("li")).toHaveCount(4);
    await expect(second.locator("li").nth(1)).toHaveCSS("padding-left", "16px");
    await second.getByText("历史街区调研").click();
    await expect(heading).toBeFocused();
  } finally { await deleteFixture(request, file); }
});

test("远端改动目录时保留本地草稿，阻止过期覆盖", async ({ page, browser, request }, info) => {
  const file = await createDocumentFixture(request, "目录协作");
  const id = file.artifactId;
  const writer = await fixtureMember("writer-" + crypto.randomUUID());
  const other = await browser.newPage(actorSession(actorHeaders(writer)));
  try {
    expect((await request.put(base + id + "/collaborators/" + writer, { data: { role: "editor" } })).ok()).toBe(true);
    await openDocument(page, id);
    const initial = await settings(page);
    await initial.getByRole("button", { name: "插入目录" }).click();
    await expect.poll(() => readArtifactRevision(request, id)).toBe(file.revision + 1);
    await openDocument(other, id);
    const local = await settings(page);
    await local.getByLabel("目录标题").fill("我的草稿");
    const remote = await settings(other);
    await remote.getByLabel("目录标题").fill("协作目录");
    await remote.getByRole("button", { name: "应用" }).click();
    await expect(local.getByRole("alert")).toContainText("已更改");
    await expect(local.getByLabel("目录标题")).toHaveValue("我的草稿");
    const apply = local.getByRole("button", { name: "应用" });
    await expect(apply).toBeDisabled();
    await apply.evaluate(el => (el as HTMLButtonElement).click());
    await expect(local).toBeVisible();
    await info.attach("toc-conflict.png", { body: await page.screenshot(), contentType: "image/png" });
    await local.getByRole("button", { name: "关闭" }).click();
    const current = await settings(page);
    await expect(current.getByLabel("目录标题")).toHaveValue("协作目录");
    await current.getByRole("button", { name: "应用" }).click();
    await expect(current).toHaveCount(0);
    await expect(page.getByLabel("文档内嵌目录")).toContainText("协作目录");
    expect(await readArtifactRevision(request, id)).toBe(file.revision + 2);
    mark("关闭", "应用");
    checkedGuard("文档", "引用 · 设置目录", "应用");
  } finally { await other.close(); await deleteFixture(request, file); }
});
