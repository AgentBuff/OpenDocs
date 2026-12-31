import { sheetHeaders, sheetSession } from "../support/sheetIdentity.js";
import { readFile } from "node:fs/promises";
import type { CellModel } from "@open-office/schema/artifact";
import { expect, test, type APIRequestContext, type Page } from "@playwright/test";
import { createDocumentFixture, deleteFixture } from "../support/fixtures.js";
import { checkedControl, checkedGuard } from "../support/toolbarChecks.js";

const base = "http://127.0.0.1:8788/api/artifacts";
const url = "https://example.test/guide?year=2026&lang=zh#budget";
const edited = "https://example.test/guide/v2";
const checked = (area: string, label: string) => checkedControl("表格", area, label);
const cell = (page: Page, pos = "0:0") => page.locator(`[data-cell="${pos}"]`);
const bar = (page: Page) => page.getByRole("toolbar", { name: "插入", exact: true });
const dialog = (page: Page) => page.getByRole("dialog");
const save = (page: Page, name = "插入") => dialog(page).getByRole("button", { name, exact: true }).click();
const snapshot = async (request: APIRequestContext, id: string) =>
  (await (await request.get(base + "/" + id + "/snapshot")).json()).artifact;
async function inMenu(page: Page, pos: string, label: string) {
  await cell(page, pos).click({ button: "right" });
  await page.getByRole("menuitem", { name: "插入", exact: true }).click();
  await page
    .getByRole("menu", { name: "插入", exact: true })
    .getByRole("menuitem", { name: label, exact: true })
    .click();
}
async function write(request: APIRequestContext, id: string, revision: number, patch: object, user?: string) {
  const transactionId = crypto.randomUUID();
  const payload = { type: "setCellLink", sheetId: "sheet-1", row: 0, column: 0, ...patch };
  return request.post(base + "/" + id + "/transactions", {
    headers: {
      "if-match": `"${revision}"`,
      "x-transaction-id": transactionId,
      ...(user ? sheetHeaders(user) : {}),
    },
    data: {
      protocolVersion: 1,
      transactionId,
      baseRevision: revision,
      artifactId: id,
      origin: "local",
      actorId: "links",
      intentId: crypto.randomUUID(),
      commands: [{ typeId: "spreadsheet." + payload.type, commandId: crypto.randomUUID(), payload }],
    },
  });
}
let id: string;
test.beforeEach(async ({ request }) => {
  const created = await request.post(base, { data: { kind: "spreadsheet", title: "表格链接" } });
  id = (await created.json()).id;
});
test.afterEach(async ({ request }) => {
  await request.delete(base + "/" + id);
});

test("插入网页链接、拒绝危险地址、打开、编辑、取消、移除和撤销", async ({ page, request, context }) => {
  await context.route("https://example.test/**", (route) =>
    route.fulfill({ contentType: "text/html", body: "<title>Budget</title>" })
  );
  await page.goto("/?doc=" + id);
  await cell(page).click();
  await page.getByRole("tab", { name: "插入" }).click();
  const open = () => bar(page).getByRole("button", { name: "链接", exact: true }).click();
  await open();
  await dialog(page).getByLabel("链接地址").fill("javascript:bad()");
  await save(page);
  await expect(dialog(page).getByRole("alert")).toContainText("HTTPS");
  await save(page, "取消");
  await expect(dialog(page)).toBeHidden();
  checked("插入链接", "取消");
  await open();
  await dialog(page).getByLabel("关闭链接设置").click();
  await expect(dialog(page)).toBeHidden();
  expect((await snapshot(request, id)).revision).toBe(1);
  checked("插入链接", "关闭链接设置");
  await open();
  await dialog(page).getByLabel("链接地址").fill(url);
  await dialog(page).getByLabel("显示文字").fill("预算 <预览>");
  const tip = dialog(page).getByLabel("链接提示");
  await tip.fill("   ");
  await save(page);
  await expect(dialog(page).getByRole("alert")).toContainText("单行文字");
  await tip.fill("年度预算");
  await save(page);
  const anchor = cell(page).getByRole("link", { name: "打开链接 A1" });
  await expect(anchor).toHaveAttribute("href", url);
  await expect(anchor).toHaveAttribute("rel", "noopener noreferrer");
  await expect(anchor).toHaveAttribute("title", "年度预算\n" + url);
  checked("插入链接", "链接提示");
  await expect(cell(page)).toHaveText("预算 <预览>");
  await expect.poll(() => snapshot(request, id)).toMatchObject({ revision: 2 });
  checked("插入", "链接");
  for (const label of ["链接地址", "显示文字", "插入"]) checked("插入链接", label);
  const popup = context.waitForEvent("page");
  await anchor.click();
  const tab = await popup;
  await expect(tab).toHaveTitle("Budget");
  expect(await tab.evaluate(() => window.opener)).toBeNull();
  await tab.close();
  checked("已链接单元格", "打开链接 A1");
  await page.reload();
  await expect(anchor).toHaveAttribute("href", url);
  await inMenu(page, "0:0", "编辑链接");
  await expect(dialog(page).getByLabel("显示文字")).toHaveValue("预算 <预览>");
  checked("右键插入（已链接）", "编辑链接");
  await expect(tip).toHaveValue("年度预算");
  await tip.fill("预算附件");
  await dialog(page).getByLabel("链接地址").fill(edited);
  await dialog(page).getByLabel("显示文字").fill("预算明细");
  await save(page, "保存");
  await expect(anchor).toHaveAttribute("href", edited);
  await expect(anchor).toHaveAttribute("title", "预算附件\n" + edited);
  checked("编辑链接", "链接提示");
  await expect(cell(page)).toHaveText("预算明细");
  for (const label of ["链接地址", "显示文字", "保存"]) checked("编辑链接", label);
  await cell(page).click();
  await page.keyboard.press("Control+k");
  await dialog(page).getByLabel("显示文字").fill("仅草稿");
  await save(page, "取消");
  await expect(dialog(page)).toBeHidden();
  await expect(cell(page)).toHaveText("预算明细");
  checked("编辑链接", "取消");
  await cell(page).click();
  await page.keyboard.press("Meta+k");
  await dialog(page).getByLabel("关闭链接设置").click();
  await expect(dialog(page)).toBeHidden();
  checked("编辑链接", "关闭链接设置");
  await inMenu(page, "0:0", "编辑链接");
  await save(page, "移除链接");
  await expect(anchor).toHaveCount(0);
  await expect(cell(page)).toHaveText("预算明细");
  await expect.poll(() => snapshot(request, id)).toMatchObject({ revision: 4 });
  expect((await snapshot(request, id)).payload.data.sheets[0].cells[0].attrs).toEqual({});
  checked("编辑链接", "移除链接");
  await page.getByTitle("撤销", { exact: true }).click();
  await expect(anchor).toHaveAttribute("href", edited);
  await page.getByTitle("重做", { exact: true }).click();
  await expect(anchor).toHaveCount(0);
  await page.reload();
  await expect(cell(page)).toHaveText("预算明细");
  await expect(anchor).toHaveCount(0);
});

test("数字和公式保留原值和样式，网页导出及严格 XLSX 往返保留链接", async ({ page, request }) => {
  expect((await write(request, id, 1, { type: "setCell", value: 21 })).ok()).toBeTruthy();
  expect((await write(request, id, 2, { type: "setCell", column: 1, formula: "=A1*2" })).ok()).toBeTruthy();
  await page.goto("/?doc=" + id);
  await expect(cell(page, "0:1")).toHaveText("42");
  await cell(page).click();
  await page.getByTitle("加粗", { exact: true }).click();
  await expect(cell(page)).toHaveCSS("font-weight", "700");
  for (const pos of ["0:0", "0:1"]) {
    await inMenu(page, pos, "链接");
    await expect(dialog(page).getByLabel("显示文字")).toHaveCount(0);
    await dialog(page).getByLabel("链接地址").fill(url);
    await save(page);
    await expect(cell(page, pos).getByRole("link")).toHaveAttribute("href", url);
  }
  checked("右键插入", "链接");
  await expect(cell(page)).toHaveCSS("font-weight", "700");
  await expect(cell(page, "0:1")).toHaveText("42");
  await expect.poll(() => snapshot(request, id)).toMatchObject({ revision: 6 });
  const html = await (await request.get(base + "/" + id + "/export/html")).text();
  expect(html).toContain('href="https://example.test/guide?year=2026&amp;lang=zh#budget"');
  expect(html).toContain(">42</a>");
  const xlsx = await request.get(base + "/" + id + "/export/xlsx");
  expect(xlsx.ok()).toBeTruthy();
  const restored = await request.post(base + "/import", {
    multipart: {
      mode: "strict",
      file: {
        name: "链接.xlsx",
        mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        buffer: await xlsx.body(),
      },
    },
  });
  expect(restored.ok(), await restored.text()).toBeTruthy();
  const result = await restored.json();
  try {
    expect(result.warnings).toEqual([]);
    const [first, second] = (await snapshot(request, result.id)).payload.data.sheets[0].cells;
    expect(first).toMatchObject({ value: 21, attrs: { hyperlink: url }, style: { font: { bold: true } } });
    expect(second).toMatchObject({ formula: "=A1*2", attrs: { hyperlink: url } });
    await page.goto("/?doc=" + result.id);
    await expect(cell(page, "0:1").getByRole("link")).toHaveAttribute("href", url);
    await expect(cell(page, "0:1")).toHaveText("42");
  } finally {
    await request.delete(base + "/" + result.id);
  }
});

test("文档选择器按权限列出目标，链接不授予访问权限", async ({ page, browser, request }) => {
  const title = "内部文档-" + id.slice(0, 8);
  const target = await createDocumentFixture(request, title);
  try {
    await page.goto("/?doc=" + id);
    await cell(page).click();
    await page.getByRole("tab", { name: "插入" }).click();
    const pick = () => bar(page).getByRole("button", { name: "在线文档", exact: true }).click();
    await pick();
    await save(page, "取消");
    await expect(dialog(page)).toBeHidden();
    checked("插入在线文档", "取消");
    await pick();
    await dialog(page).getByLabel("关闭链接设置").click();
    await expect(dialog(page)).toBeHidden();
    checked("插入在线文档", "关闭链接设置");
    await pick();
    await dialog(page)
      .getByLabel("搜索在线文档")
      .fill("不存在" + id);
    await expect(dialog(page)).toContainText("没有匹配的文件");
    await dialog(page).getByLabel("搜索在线文档").fill(title);
    await dialog(page).getByRole("radio", { name: title, exact: true }).check();
    await save(page);
    await expect(cell(page)).toHaveText("在线文档");
    const href = new URL("/?doc=" + target.artifactId + "&shared=1", page.url()).href;
    await expect(cell(page).getByRole("link")).toHaveAttribute("href", href);
    checked("插入", "在线文档");
    checked("插入在线文档", "搜索在线文档");
    checked("插入在线文档", "插入");
    await inMenu(page, "1:0", "在线文档");
    await dialog(page).getByLabel("搜索在线文档").fill(title);
    await dialog(page).getByRole("radio", { name: title, exact: true }).check();
    await dialog(page).getByLabel("显示文字").fill("项目入口");
    await save(page);
    await expect(cell(page, "1:0")).toHaveText("项目入口");
    await expect(cell(page, "1:0").getByRole("link")).toHaveAttribute("href", href);
    checked("插入在线文档", "显示文字");
    checked("右键插入", "在线文档");
    await inMenu(page, "1:0", "在线文档");
    await expect(dialog(page).getByLabel("显示文字")).toHaveValue("项目入口");
    await page.keyboard.press("Escape");
    await expect(dialog(page)).toBeHidden();
    checked("右键插入（已链接）", "在线文档");
    await inMenu(page, "1:0", "批注");
    await expect(page.getByLabel("批注内容")).toBeVisible();
    checked("右键插入（已链接）", "批注");
    await expect.poll(() => snapshot(request, id)).toMatchObject({ revision: 3 });
    expect(JSON.stringify(await snapshot(request, id))).not.toContain(title);
    if (process.env.SHEET_TEST_KEY) {
      const reader = await browser.newPage(sheetSession("sheet-link-reader"));
      const grant = async (file: string) =>
        expect(
          (
            await request.put(base + "/" + file + "/collaborators/sheet-link-reader", { data: { role: "viewer" } })
          ).ok()
        ).toBeTruthy();
      try {
        await grant(id);
        await reader.goto(page.url() + "&shared=1");
        await expect(reader.getByRole("main", { name: "只读表格" })).toBeVisible();
        const opened = reader.context().waitForEvent("page");
        await cell(reader).getByRole("link").click();
        const doc = await opened;
        await expect(doc.locator(".viewer-error")).toBeVisible();
        await expect(doc.locator("body")).not.toContainText(title);
        await grant(target.artifactId);
        await doc.reload();
        await expect(doc.locator(".document-reader header")).toContainText(title);
        await doc.close();
      } finally {
        await reader.close();
      }
    }
  } finally {
    await deleteFixture(request, target);
  }
});

test("服务端校验、保护区域与编辑期间的远端修改", async ({ page, request }) => {
  for (const payload of [
    { href: url, tooltip: "a".repeat(256) },
    { href: null, tooltip: "孤立提示" },
    { type: "setCell", value: "目录", attrs: { linkTooltip: "孤立提示" } },
    { href: "javascript:bad()" },
    { href: "https://me:secret@example.test" },
    { href: "file:///a" },
    { type: "setCell", value: "伪装", attrs: { hyperlink: "data:text/html,test" } },
  ]) {
    expect((await write(request, id, 1, payload)).status()).toBe(400);
  }
  expect((await snapshot(request, id)).revision).toBe(1);
  await page.goto("/?doc=" + id);
  await cell(page).click();
  await page.keyboard.press("Control+k");
  await dialog(page).getByLabel("链接地址").fill(url);
  expect((await write(request, id, 1, { href: edited, text: "远端内容" })).ok()).toBeTruthy();
  await expect(cell(page)).toHaveText("远端内容");
  await save(page);
  await expect(dialog(page).getByRole("alert")).toContainText("单元格已发生变化");
  await page.keyboard.press("Escape");
  await expect(cell(page).getByRole("link")).toHaveAttribute("href", edited);
  if (process.env.SHEET_TEST_KEY) {
    const user = "sheet-link-editor";
    await request.put(base + "/" + id + "/collaborators/" + user, { data: { role: "editor" } });
    const rule = {
      sheetId: "sheet-1",
      range: { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 },
      defaultAccess: "hidden",
      members: {},
    };
    expect(
      (
        await request.put(base + "/" + id + "/spreadsheet-protections", {
          data: { expectedRevision: 2, expectedVersion: 0, rules: [rule] },
        })
      ).ok()
    ).toBeTruthy();
    expect((await write(request, id, 2, { href: url }, user)).status()).toBe(403);
    const hidden = await request.get(base + "/" + id + "/snapshot", { headers: sheetHeaders(user) });
    expect(hidden.ok()).toBeTruthy();
    expect(await hidden.text()).not.toContain(edited);
  }
});

test("直接改字、切换下拉选项和复制工作表保留单元格链接", async ({ page, request }) => {
  expect((await write(request, id, 1, { href: url, text: "未开始" })).ok()).toBeTruthy();
  expect((await write(request, id, 2, { type: "setCell", column: 1, formula: "=6*7" })).ok()).toBeTruthy();
  expect((await write(request, id, 3, { column: 1, href: edited })).ok()).toBeTruthy();
  await page.goto("/?doc=" + id);
  const a1 = cell(page);
  const b1 = cell(page, "0:1");
  await expect(b1).toHaveText("42");
  await a1.dblclick();
  const input = page.locator("input.ss-grid__editor");
  await input.fill("进行中");
  await input.press("Enter");
  await expect(a1).toHaveText("进行中");
  await expect(a1.getByRole("link")).toHaveAttribute("href", url);
  await a1.click();
  await page.getByRole("tab", { name: "插入", exact: true }).click();
  await bar(page).getByRole("button", { name: "下拉选项", exact: true }).click();
  const dropdownDialog = page.getByRole("dialog", { name: "数据验证", exact: true });
  await expect(dropdownDialog).toBeVisible();
  await dropdownDialog.getByLabel("下拉选项", { exact: true }).fill("未开始\n进行中\n已完成\n已延期");
  await dropdownDialog.getByRole("button", { name: "应用验证", exact: true }).click();
  await expect(page.getByText("已同步 · revision 6", { exact: true })).toBeVisible();
  await expect(a1.getByRole("link")).toHaveAttribute("href", url);
  await page.getByRole("button", { name: "展开 A1 下拉选项" }).click();
  await expect(page.getByRole("listbox", { name: "下拉选项" }).getByRole("option")).toHaveText(["未开始", "进行中", "已完成", "已延期"]);
  await page.getByRole("option", { name: "已完成", exact: true }).click();
  await expect(a1).toHaveText("已完成");
  await expect(a1.getByRole("link")).toHaveAttribute("href", url);
  await expect.poll(() => snapshot(request, id)).toMatchObject({ revision: 7 });
  checked("插入", "下拉选项");
  const sheets = page.locator(".ss__sheet-tab");
  await sheets.first().click({ button: "right" });
  await page.getByRole("menuitem", { name: "复制工作表", exact: true }).click();
  await expect(sheets).toHaveCount(2);
  await expect(sheets.last()).toHaveClass(/is-active/);
  await expect.poll(() => snapshot(request, id)).toMatchObject({ revision: 8 });
  for (const sheet of (await snapshot(request, id)).payload.data.sheets) {
    expect(sheet.cells).toEqual(
      expect.arrayContaining([
        expect.objectContaining({ row: 0, column: 0, value: "已完成", attrs: { hyperlink: url } }),
        expect.objectContaining({ row: 0, column: 1, formula: "=6*7", attrs: { hyperlink: edited } }),
      ])
    );
  }
  await page.reload();
  await sheets.last().click();
  await expect(a1).toHaveText("已完成");
  await expect(a1.getByRole("link")).toHaveAttribute("href", url);
  await expect(b1).toHaveText("42");
  await expect(b1.getByRole("link")).toHaveAttribute("href", edited);
});

const sheetMode = "单元格 / 工作表";
const mode = (page: Page, name = sheetMode) => dialog(page).getByRole("button", { name, exact: true });
const jump = (page: Page) => cell(page).getByRole("button", { name: "跳转表内链接 A1" });
const activeTab = (page: Page) => page.locator(".ss__sheet-tab.is-active");
const range = { startRow: 2, endRow: 3, startColumn: 1, endColumn: 2 };

test("表内链接跨表选择区域，改名、只读访问、XLSX 往返、删除和撤销", async ({ page, request, browser }) => {
  const name = "财务 & O'Brien";
  expect((await write(request, id, 1, { type: "createSheet", id: "detail", name })).ok()).toBeTruthy();
  expect((await write(request, id, 2, { type: "setCell", sheetId: "detail", row: 2, column: 1, value: 42 })).ok()).toBeTruthy();
  await page.goto("/?doc=" + id);
  await cell(page).click();
  await page.keyboard.press("Control+k");
  await mode(page).click();
  const dest = dialog(page).getByLabel("目标工作表");
  const ref = dialog(page).getByLabel("单元格或区域");
  await expect(dest).toBeVisible();
  checked("插入链接", sheetMode);
  await mode(page, "网页").click();
  await expect(dialog(page).getByLabel("链接地址")).toBeVisible();
  checked("插入表内链接", "网页");
  await mode(page).click();
  await dest.selectOption({ label: name });
  for (const bad of ["A0", "A1:B2:C3", "XFE1", "A1048577", "https://example.org"]) {
    await ref.fill(bad);
    await save(page);
    await expect(dialog(page).getByRole("alert")).toContainText("XFD1048576");
  }
  await ref.fill("$b$3:C4");
  await dialog(page).getByLabel("链接提示").fill("查看月度总计");
  await dialog(page).getByLabel("显示文字").fill("明细");
  await save(page);
  await expect(jump(page)).toBeVisible();
  await expect(cell(page)).toHaveText("明细");
  await expect(jump(page)).toHaveAttribute("aria-description", "查看月度总计");
  checked("插入表内链接", "链接提示");
  await expect.poll(() => snapshot(request, id)).toMatchObject({ revision: 4 });
  const source = async () => (await snapshot(request, id)).payload.data.sheets[0].cells[0];
  expect(await source()).toMatchObject({ value: "明细", attrs: { internalLink: { sheetId: "detail", range } } });
  for (const label of ["目标工作表", "单元格或区域", "显示文字", "插入"]) checked("插入表内链接", label);
  await jump(page).click();
  await expect(activeTab(page)).toContainText(name);
  await expect(cell(page, "2:1")).toHaveText("42");
  await expect(cell(page, "2:1")).toHaveClass(/is-active/);
  await expect(cell(page, "3:2")).toHaveClass(/is-selected/);
  expect((await snapshot(request, id)).revision).toBe(4);
  checked("表内链接单元格", "跳转表内链接 A1");
  const html = await (await request.get(base + "/" + id + "/export/html")).text();
  expect(html).toContain('href="#sheet-1-2-1" title="查看月度总计">明细</a>');
  expect(html).toContain('id="sheet-1-2-1"');
  const file = await request.get(base + "/" + id + "/export/xlsx");
  const uploaded = await request.post(base + "/import", { multipart: { mode: "strict",
    file: { name: "表内链接.xlsx", mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", buffer: await file.body() } } });
  expect(uploaded.ok(), await uploaded.text()).toBeTruthy();
  const result = await uploaded.json();
  try {
    expect(result.warnings).toEqual([]);
    const [first, second] = (await snapshot(request, result.id)).payload.data.sheets;
    expect(second.name).toBe(name);
    expect(first.cells[0].attrs.internalLink).toEqual({ sheetId: second.id, range });
    expect(first.cells[0].attrs.linkTooltip).toBe("查看月度总计");
  } finally {
    await request.delete(base + "/" + result.id);
  }
  const action = async (name: string) => {
    await page.locator(".ss__sheet-tab").last().click({ button: "right" });
    await page.getByRole("menuitem", { name, exact: true }).click();
  };
  await action("重命名工作表");
  await page.locator(".ss__sheet-rename").fill("收支明细");
  await page.locator(".ss__sheet-rename").press("Enter");
  await expect.poll(() => snapshot(request, id)).toMatchObject({ revision: 5 });
  await page.reload();
  await expect(jump(page)).toHaveAttribute("title", "查看月度总计\n跳转到 收支明细!B3:C4");
  checked("工作表操作", "重命名工作表");
  await jump(page).click();
  await expect(activeTab(page)).toContainText("收支明细");
  if (process.env.SHEET_TEST_KEY) {
    const user = "internal-reader";
    await request.put(base + "/" + id + "/collaborators/" + user, { data: { role: "viewer" } });
    const reader = await browser.newPage(sheetSession(user));
    try {
      await reader.goto(page.url() + "&shared=1");
      await expect(reader.getByRole("main", { name: "只读表格" })).toBeVisible();
      await jump(reader).click();
      await expect(activeTab(reader)).toContainText("收支明细");
      await expect(cell(reader, "3:2")).toHaveClass(/is-selected/);
      expect((await snapshot(request, id)).revision).toBe(5);
    } finally {
      await reader.close();
    }
  }
  await action("删除工作表");
  await expect.poll(() => snapshot(request, id)).toMatchObject({ revision: 6 });
  await expect(jump(page)).toHaveCount(0);
  await expect(cell(page)).toHaveText("明细");
  checked("工作表操作", "删除工作表");
  await page.getByTitle("撤销", { exact: true }).click();
  await expect(jump(page)).toBeVisible();
  await jump(page).click();
  await expect(activeTab(page)).toContainText("收支明细");
});

test("网页和表内链接可切换，留空跳转 A1，复制表和手动改字后仍能定位远端空格", async ({ request, page }) => {
  expect((await write(request, id, 1, { href: url, text: "入口" })).ok()).toBeTruthy();
  await page.goto("/?doc=" + id);
  await inMenu(page, "0:0", "编辑链接");
  await mode(page).click();
  const ref = dialog(page).getByLabel("单元格或区域");
  await expect(ref).toHaveValue("");
  checked("编辑链接", sheetMode);
  await save(page, "保存");
  await expect(jump(page)).toBeVisible();
  await expect.poll(() => snapshot(request, id)).toMatchObject({ revision: 3 });
  const internal = async () => (await snapshot(request, id)).payload.data.sheets[0].cells[0].attrs.internalLink;
  expect((await internal()).range).toEqual({ startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 });
  await cell(page, "2:0").click();
  await jump(page).click();
  await expect(cell(page)).toHaveClass(/is-active/);
  await cell(page).dblclick();
  await page.locator(".ss-grid__editor").fill("新入口");
  await page.locator(".ss-grid__editor").press("Enter");
  await expect(jump(page)).toBeVisible();
  await inMenu(page, "0:0", "编辑链接");
  await expect(ref).toHaveValue("A1");
  await mode(page, "网页").click();
  await dialog(page).getByLabel("链接地址").fill(edited);
  await save(page, "保存");
  await expect(cell(page).getByRole("link")).toHaveAttribute("href", edited);
  await expect.poll(() => snapshot(request, id)).toMatchObject({ revision: 5 });
  expect(await internal()).toBeUndefined();
  checked("编辑表内链接", "网页");
  await inMenu(page, "0:0", "编辑链接");
  await mode(page).click();
  await ref.fill("DE1345:DF1346");
  await dialog(page).getByLabel("链接提示").fill("远端明细");
  await dialog(page).getByLabel("显示文字").fill("去远处");
  await save(page, "保存");
  await expect.poll(() => snapshot(request, id)).toMatchObject({ revision: 6 });
  await expect(cell(page)).toHaveText("去远处");
  await expect(jump(page)).toHaveAttribute("aria-description", "远端明细");
  checked("编辑表内链接", "链接提示");
  expect((await internal()).range).toEqual({ startRow: 1344, endRow: 1345, startColumn: 108, endColumn: 109 });
  for (const label of ["单元格或区域", "显示文字", "保存"]) checked("编辑表内链接", label);
  await page.locator(".ss__sheet-tab").first().click({ button: "right" });
  await page.getByRole("menuitem", { name: "复制工作表" }).click();
  await expect.poll(() => snapshot(request, id)).toMatchObject({ revision: 7 });
  const copy = (await snapshot(request, id)).payload.data.sheets[1];
  expect(copy.cells[0].attrs.internalLink.sheetId).toBe(copy.id);
  expect(copy.cells[0].attrs.linkTooltip).toBe("远端明细");
  checked("工作表操作", "复制工作表");
  await expect(activeTab(page)).toContainText("副本");
  await jump(page).click();
  await expect(cell(page, "1344:108")).toHaveClass(/is-active/);
  await expect(activeTab(page)).toContainText("副本");
  await page.reload();
  await inMenu(page, "0:0", "编辑链接");
  await save(page, "移除链接");
  await expect.poll(() => snapshot(request, id)).toMatchObject({ revision: 8 });
  await expect(jump(page)).toHaveCount(0);
  await expect(cell(page)).toHaveText("去远处");
  checked("编辑表内链接", "移除链接");
});

test("表内链接拒绝无效工作表、混合链接和隐藏目标", async ({ request, browser }) => {
  const target = { sheetId: "sheet-1", range };
  const payload = { type: "setCellInternalLink", target, text: "目录", tooltip: "内部专用" };
  const raw = { type: "setCell", value: "目录", attrs: { internalLink: target } };
  for (const invalid of [{ ...payload, target: { ...target, sheetId: "missing" } },
    { ...raw, attrs: { ...raw.attrs, hyperlink: url } }, { ...raw, attrs: { internalLink: { ...target, range: { ...range, endColumn: 16384 } } } }]) {
    expect((await write(request, id, 1, invalid)).status()).toBe(400);
  }
  expect((await write(request, id, 1, payload)).ok()).toBeTruthy();
  if (!process.env.SHEET_TEST_KEY) return;
  const user = "internal-editor";
  await request.put(base + "/" + id + "/collaborators/" + user, { data: { role: "editor" } });
  const rule = { sheetId: "sheet-1", range: { ...range, startRow: 3, startColumn: 2 }, defaultAccess: "hidden", members: {} };
  expect((await request.put(base + "/" + id + "/spreadsheet-protections", {
    data: { expectedRevision: 2, expectedVersion: 0, rules: [rule] },
  })).ok()).toBeTruthy();
  for (const patch of [payload, raw]) expect((await write(request, id, 2, { ...patch, row: 1 }, user)).status()).toBe(403);
  const masked = await request.get(base + "/" + id + "/snapshot", { headers: sheetHeaders(user) });
  expect((await masked.json()).artifact.payload.data.sheets[0].cells[0]).toMatchObject({ value: "目录", attrs: {} });
  expect(await masked.text()).not.toContain("internalLink");
  expect(await masked.text()).not.toContain("内部专用");
  const html = await request.get(base + "/" + id + "/export/html", { headers: sheetHeaders(user) });
  expect(html.ok()).toBeTruthy();
  expect(await html.text()).not.toContain("内部专用");
  const editor = await browser.newPage(sheetSession(user));
  try {
    await editor.goto("/?doc=" + id + "&shared=1");
    await expect(cell(editor, "3:2")).toHaveAttribute("data-access", "hidden");
    await selectAcross(editor, "1:0", "1:1");
    await editor.keyboard.press("Control+k");
    await mode(editor).click();
    await dialog(editor).getByLabel("单元格或区域").fill("B3:C4");
    await save(editor);
    await expect(dialog(editor).getByRole("alert")).toContainText("目标区域包含不可查看的单元格");
    for (const name of ["单元格或区域", "插入"]) checked("批量插入表内链接", name);
    await save(editor, "取消");
    await expect(cell(editor, "1:0").getByRole("button")).toHaveCount(0);
  } finally { await editor.close(); }
  const original = await snapshot(request, id);
  expect(original.revision).toBe(2);
  expect(original.payload.data.sheets[0].cells).toHaveLength(1);
  expect(original.payload.data.sheets[0].cells[0].attrs.internalLink).toEqual(target);
});


test("链接面板切换、关闭和取消不提交草稿，重新指定目标后只更新链接", async ({ page, request }) => {
  expect((await write(request, id, 1, { type: "createSheet", id: "second", name: "目标表" })).ok()).toBeTruthy();
  await page.goto("/?doc=" + id);
  for (const edit of [false, true]) {
    const outer = edit ? "编辑链接" : "插入链接";
    const inner = edit ? "编辑表内链接" : "插入表内链接";
    const open = async () => {
      await cell(page).click();
      await page.keyboard.press("Control+k");
      await mode(page, "网页").click();
      await expect(mode(page, "网页")).toHaveAttribute("aria-pressed", "true");
      await expect(dialog(page).getByLabel("链接地址")).toBeVisible();
      checked(outer, "网页");
      await mode(page).click();
      await mode(page).click();
      await expect(mode(page)).toHaveAttribute("aria-pressed", "true");
      await expect(dialog(page).getByLabel("单元格或区域")).toHaveValue(edit ? "B2" : "");
      checked(inner, sheetMode);
    };
    for (const label of ["关闭链接设置", "取消"]) {
      await open();
      await dialog(page).getByLabel("单元格或区域").fill("D6");
      await save(page, label);
      await expect(dialog(page)).toBeHidden();
      expect((await snapshot(request, id)).revision).toBe(edit ? 3 : 2);
      checked(inner, label);
    }
    await open();
    if (edit) await dialog(page).getByLabel("目标工作表").selectOption("second");
    else await dialog(page).getByLabel("单元格或区域").fill("B2");
    await save(page, edit ? "保存" : "插入");
    await expect.poll(() => snapshot(request, id)).toMatchObject({ revision: edit ? 4 : 3 });
  }
  await jump(page).click();
  await expect(activeTab(page)).toContainText("目标表");
  await expect(cell(page, "1:1")).toHaveClass(/is-active/);
  checked("编辑表内链接", "目标工作表");
});

async function selectAcross(page: Page, start: string, end: string) {
  await cell(page, start).click();
  await cell(page, end).click({ modifiers: ["Shift"] });
}

async function seedLinkRange(page: Page, request: APIRequestContext) {
  for (const [column, data] of [{ value: 21 }, { formula: "=A1*2" }, { value: "预算明细" }].entries()) {
    expect((await write(request, id, column + 1, { type: "setCell", column, ...data })).ok()).toBeTruthy();
  }
  await page.goto("/?doc=" + id);
  await expect(cell(page, "0:1")).toHaveText("42");
  await cell(page).click();
  await page.getByTitle("加粗", { exact: true }).click();
  await expect(page.locator(".ss__status")).toHaveText("已同步 · revision 5");
  await page.getByRole("tab", { name: "插入" }).click();
}

const batchBar = (page: Page, name = "链接") => bar(page).getByRole("button", { name, exact: true }).click();

for (const internal of [false, true]) {
  test(`批量${internal ? "表内" : "网页"}链接保留混合选区原值，一次撤销、重做与严格 XLSX 往返`, async ({ page, request }, info) => {
    await seedLinkRange(page, request);
    const box = dialog(page);
    const skip = box.getByRole("checkbox", { name: "跳过空白单元格" });
    const revision = async (n: number) => {
      await expect(page.locator(".ss__status")).toHaveText("已同步 · revision " + n);
      expect((await snapshot(request, id)).revision).toBe(n);
    };
    const read = async () => (await snapshot(request, id)).payload.data.sheets[0].cells;
    const verifyValues = (cells: CellModel[]) => {
      expect(cells).toHaveLength(3);
      expect(cells.find(c => c.column === 0)).toMatchObject({ value: 21, style: { font: { bold: true } } });
      expect(cells.find(c => c.column === 1)).toMatchObject({ formula: "=A1*2" });
      expect(cells.find(c => c.column === 2)).toMatchObject({ value: "预算明细" });
    };
    for (const edit of [false, true]) {
      const area = "批量" + (edit ? "编辑" : "插入") + (internal ? "表内" : "") + "链接";
      const open = async () => {
        await selectAcross(page, "0:3", "0:0");
        if (edit) await inMenu(page, "0:1", "编辑链接");
        else await batchBar(page);
        await expect(box).toContainText("A1:D1");
        await expect(box.getByLabel("显示文字")).toHaveCount(0);
        await expect(box).toContainText("应用到 4 个单元格");
        if (internal) await mode(page).click();
      };
      for (const action of ["取消", "关闭链接设置"]) {
        await open();
        await skip.check();
        await save(page, action);
        await expect(box).toBeHidden();
        await revision(edit ? 8 : 5);
        checked(area, action);
      }
      await open();
      await expect(skip).not.toBeChecked();
      if (internal) {
        await mode(page, "网页").click();
        await expect(box.getByLabel("链接地址")).toBeVisible();
        await mode(page).click();
        await box.getByLabel("目标工作表").selectOption("sheet-1");
        await box.getByLabel("单元格或区域").fill(edit ? "B4" : "B3:C4");
      } else {
        await mode(page).click();
        await expect(box.getByLabel("目标工作表")).toBeVisible();
        await mode(page, "网页").click();
        await box.getByLabel("链接地址").fill(edit ? edited : url);
      }
      await skip.check();
      await expect(box).toContainText("应用到 3 个单元格");
      const tip = edit ? "调整后预算" : "门店预算";
      await box.getByLabel("链接提示").fill(tip);
      await info.attach(area, { body: await box.screenshot(), contentType: "image/png" });
      await save(page, edit ? "保存" : "插入");
      await expect(box).toBeHidden();
      await revision(edit ? 9 : 6);
      const current = await read();
      verifyValues(current);
      const attrs = internal
        ? { internalLink: { sheetId: "sheet-1", range: edit ? { startRow: 3, endRow: 3, startColumn: 1, endColumn: 1 } : range } }
        : { hyperlink: edit ? edited : url };
      for (const c of current) expect(c.attrs).toMatchObject({ ...attrs, linkTooltip: tip });
      await expect(cell(page, "0:1").locator(".ss-grid__link")).toHaveAttribute("aria-description", tip);
      checked(area, "链接提示");
      await expect(cell(page, "0:1")).toHaveText("42");
      for (const label of ["网页", sheetMode, "跳过空白单元格", edit ? "保存" : "插入",
        ...(internal ? ["目标工作表", "单元格或区域"] : ["链接地址"])]) checked(area, label);
      if (!edit) {
        await page.getByTitle("撤销", { exact: true }).click();
        await revision(7);
        const undone = await read();
        verifyValues(undone);
        for (const c of undone) expect(c.attrs).toEqual({});
        await page.getByTitle("重做", { exact: true }).click();
        await revision(8);
        for (const c of await read()) expect(c.attrs).toMatchObject(attrs);
        await page.getByRole("button", { name: "文件", exact: true }).click();
        const [download] = await Promise.all([
          page.waitForEvent("download"),
          page.getByRole("menuitem", { name: "导出 Excel (.xlsx)", exact: true }).click(),
        ]);
        const bytes = await readFile(await download.path());
        await info.attach(internal ? "批量表内链接.xlsx" : "批量网页链接.xlsx", {
          body: bytes, contentType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        });
        const restored = await request.post(base + "/import", { multipart: { mode: "strict",
          file: { name: "批量链接.xlsx", mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", buffer: bytes } } });
        expect(restored.ok(), await restored.text()).toBeTruthy();
        const result = await restored.json();
        try {
          expect(result.warnings).toEqual([]);
          const sheet = (await snapshot(request, result.id)).payload.data.sheets[0];
          verifyValues(sheet.cells);
          for (const c of sheet.cells) expect(c.attrs.linkTooltip).toBe(tip);
          checked("文件菜单", "导出 Excel (.xlsx)");
          for (const c of sheet.cells) expect(c.attrs).toMatchObject(internal ? { internalLink: { sheetId: sheet.id, range } } : attrs);
        } finally { await request.delete(base + "/" + result.id); }
      } else {
        await page.reload();
        await expect(cell(page, "0:1")).toHaveText("42");
        await selectAcross(page, "0:0", "0:3");
        await page.keyboard.press("Control+k");
        if (internal) await mode(page).click();
        await save(page, "移除链接");
        await revision(10);
        const stripped = await read();
        verifyValues(stripped);
        for (const c of stripped) expect(c.attrs).toEqual({});
        checked(area, "移除链接");
        await page.getByTitle("撤销", { exact: true }).click();
        await revision(11);
        for (const c of await read()) expect(c.attrs).toMatchObject(attrs);
      }
    }
  });
}

test("批量插入在线文档不会在空白格泄露原件名称，保留公式和已有文字", async ({ page, request }, info) => {
  const title = "仅限内部-" + id.slice(0, 8);
  const target = await createDocumentFixture(request, title);
  try {
    await seedLinkRange(page, request);
    await selectAcross(page, "0:0", "0:3");
    const box = dialog(page);
    for (const action of ["取消", "关闭链接设置"]) {
      await batchBar(page, "在线文档");
      await expect(box).toContainText("A1:D1");
      await save(page, action);
      await expect(box).toBeHidden();
      expect((await snapshot(request, id)).revision).toBe(5);
      checked("批量插入在线文档", action);
    }
    for (const skip of [true, false]) {
      await batchBar(page, "在线文档");
      await box.getByLabel("搜索在线文档").fill(title);
      await box.getByRole("radio", { name: title, exact: true }).check();
      if (skip) await box.getByLabel("跳过空白单元格").check();
      await expect(box).toContainText(skip ? "应用到 3 个单元格" : "应用到 4 个单元格");
      await expect(box.getByLabel("显示文字")).toHaveCount(0);
      await info.attach(skip ? "批量插入在线文档" : "在线文档填入空白格", { body: await box.screenshot(), contentType: "image/png" });
      await save(page);
      await expect(box).toBeHidden();
      await expect(page.locator(".ss__status")).toHaveText("已同步 · revision " + (skip ? 6 : 7));
      const current = await snapshot(request, id);
      const sources = current.payload.data.sheets[0].cells;
      expect(sources).toHaveLength(skip ? 3 : 4);
      expect(JSON.stringify(current)).not.toContain(title);
      const href = new URL("/?doc=" + target.artifactId + "&shared=1", page.url()).href;
      for (const source of sources) expect(source.attrs.hyperlink).toBe(href);
      await expect(cell(page)).toHaveText("21");
      await expect(cell(page, "0:1")).toHaveText("42");
      await expect(cell(page, "0:2")).toHaveText("预算明细");
      await expect(cell(page, "0:3")).toHaveText(skip ? "" : "在线文档");
    }
    for (const label of ["搜索在线文档", "跳过空白单元格", "插入"]) checked("批量插入在线文档", label);
  } finally { await deleteFixture(request, target); }
});

test("批量链接遇到非首格并发修改时拒绝整批写入，重新打开可应用并跳过相同链接", async ({ page, request }) => {
  await seedLinkRange(page, request);
  await selectAcross(page, "0:0", "0:2");
  await batchBar(page);
  await dialog(page).getByLabel("链接地址").fill(url);
  expect((await write(request, id, 5, { type: "setCell", column: 1, value: "远端修订" })).ok()).toBeTruthy();
  await expect(cell(page, "0:1")).toHaveText("远端修订");
  await save(page);
  await expect(dialog(page).getByRole("alert")).toContainText("重新确认选区");
  const current = await snapshot(request, id);
  expect(current.revision).toBe(6);
  for (const c of current.payload.data.sheets[0].cells) expect(c.attrs.hyperlink).toBeUndefined();
  await page.keyboard.press("Escape");
  await selectAcross(page, "0:0", "0:2");
  await batchBar(page);
  await dialog(page).getByLabel("链接地址").fill(url);
  await save(page);
  await expect(page.locator(".ss__status")).toHaveText("已同步 · revision 7");
  await expect(page.locator(".ss-grid__viewport")).toBeFocused();
  await page.keyboard.press("Control+k");
  await expect(dialog(page).getByLabel("链接地址")).toHaveValue(url);
  await save(page, "保存");
  await expect(dialog(page)).toBeHidden();
  await expect(cell(page, "0:1")).toHaveText("远端修订");
  expect((await snapshot(request, id)).revision).toBe(7);
});

test("批量链接对合并格只写一次，选区包含复选框时禁用三个入口", async ({ page, request }) => {
  expect((await write(request, id, 1, { type: "mergeCells", range: { startRow: 0, endRow: 0, startColumn: 0, endColumn: 1 } })).ok()).toBeTruthy();
  expect((await write(request, id, 2, { type: "setCell", column: 3, value: false, attrs: { widget: "checkbox" } })).ok()).toBeTruthy();
  await page.goto("/?doc=" + id);
  await selectAcross(page, "0:0", "0:2");
  await page.keyboard.press("Control+k");
  await expect(dialog(page)).toContainText("应用到 2 个单元格");
  await dialog(page).getByLabel("链接地址").fill(url);
  await save(page);
  await expect(page.locator(".ss__status")).toHaveText("已同步 · revision 4");
  const sources = (await snapshot(request, id)).payload.data.sheets[0].cells;
  expect(sources.filter((c: CellModel) => c.attrs.hyperlink).map((c: CellModel) => c.column).sort()).toEqual([0, 2]);
  await selectAcross(page, "0:2", "0:4");
  await page.getByRole("tab", { name: "插入" }).click();
  for (const name of ["链接", "在线文档"]) await expect(bar(page).getByRole("button", { name, exact: true })).toBeDisabled();
  await page.keyboard.press("Control+k");
  await expect(dialog(page)).toHaveCount(0);
  await cell(page, "0:4").click({ button: "right" });
  await page.getByRole("menuitem", { name: "插入", exact: true }).click();
  const blocked = page.getByRole("menuitem", { name: "链接", exact: true });
  await expect(blocked).toBeDisabled();
  await blocked.evaluate(node => (node as HTMLButtonElement).click());
  await expect(dialog(page)).toHaveCount(0);
  expect((await snapshot(request, id)).revision).toBe(4);
  checkedGuard("表格", "右键插入", "链接");
  await page.locator(".ss__ctxmenu-overlay").click({ position: { x: 5, y: 5 } });
  await selectAcross(page, "0:4", "0:5");
  await inMenu(page, "0:4", "链接");
  await expect(dialog(page)).toContainText("E1:F1");
  await dialog(page).getByLabel("链接地址").fill(edited);
  await save(page);
  await expect(page.locator(".ss__status")).toHaveText("已同步 · revision 5");
  for (const column of [4, 5]) await expect(cell(page, "0:" + column).getByRole("link")).toHaveAttribute("href", edited);
  checked("右键插入", "链接");
});

test("受限编辑者选区含一个只读格时不允许部分写入链接", async ({ request, browser }) => {
  test.skip(!process.env.SHEET_TEST_KEY, "Requires distinct editor sessions");
  const user = "batch-link-editor";
  expect((await request.put(base + "/" + id + "/collaborators/" + user, { data: { role: "editor" } })).ok()).toBeTruthy();
  const rule = { sheetId: "sheet-1", range: { startRow: 0, endRow: 0, startColumn: 1, endColumn: 1 }, defaultAccess: "view", members: {} };
  expect((await request.put(base + "/" + id + "/spreadsheet-protections", {
    data: { expectedRevision: 1, expectedVersion: 0, rules: [rule] },
  })).ok()).toBeTruthy();
  const page = await browser.newPage(sheetSession(user));
  try {
    await page.goto("/?doc=" + id + "&shared=1");
    await expect(cell(page, "0:1")).toHaveAttribute("data-access", "view");
    await selectAcross(page, "0:0", "0:2");
    await page.getByRole("tab", { name: "插入" }).click();
    for (const name of ["链接", "在线文档"]) {
      const button = bar(page).getByRole("button", { name, exact: true });
      await expect(button).toBeDisabled();
      await button.evaluate(node => (node as HTMLButtonElement).click());
      await expect(dialog(page)).toHaveCount(0);
      expect((await snapshot(request, id)).revision).toBe(1);
      checkedGuard("表格", "插入", name);
    }
    await page.keyboard.press("Control+k");
    await expect(dialog(page)).toHaveCount(0);
    expect((await snapshot(request, id)).revision).toBe(1);
    await selectAcross(page, "0:2", "0:3");
    await batchBar(page);
    await dialog(page).getByLabel("链接地址").fill(url);
    await save(page);
    await expect(dialog(page)).toBeHidden();
    const result = await snapshot(request, id);
    expect(result.revision).toBe(2);
    expect(result.payload.data.sheets[0].cells.map((c: CellModel) => c.column).sort()).toEqual([2, 3]);
    checked("插入", "链接");
    const title = "可访问原件-" + id.slice(0, 8);
    const headers = sheetHeaders(user);
    const target = await request.post(base, { headers, data: { kind: "document", title } });
    expect(target.ok()).toBeTruthy();
    const targetId = (await target.json()).id;
    try {
      await selectAcross(page, "0:4", "0:5");
      await batchBar(page, "在线文档");
      await dialog(page).getByLabel("搜索在线文档").fill(title);
      await dialog(page).getByRole("radio", { name: title, exact: true }).check();
      await save(page);
      await expect(dialog(page)).toBeHidden();
      const saved = await snapshot(request, id);
      expect(saved.revision).toBe(3);
      const cells: CellModel[] = saved.payload.data.sheets[0].cells;
      expect(cells.map(c => c.column).sort()).toEqual([2, 3, 4, 5]);
      for (const c of cells.filter(c => c.column >= 4)) expect(c.attrs.hyperlink).toContain(targetId);
      checked("插入", "在线文档");
    } finally { await request.delete(base + "/" + targetId, { headers }); }
  } finally { await page.close(); }
});

const externalBook = new URL("../../../../../fixtures/spreadsheet/link_tips.xlsx", import.meta.url);
const mimeXlsx = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";

async function uploadBook(page: Page, buffer: Buffer, strict: boolean) {
  await page.goto("/");
  await page.getByRole("button", { name: /^(账号菜单，|工作区设置$)/ }).filter({ visible: true }).first().click();
  await page.getByLabel("导入策略").click();
  const mode = strict ? "有损内容直接拒绝" : "兼容导入并报告降级";
  await page.getByRole("option", { name: mode }).click();
  await expect(page.getByLabel("导入策略")).toContainText(mode);
  await page.keyboard.press("Escape");
  const [picker] = await Promise.all([page.waitForEvent("filechooser"), page.locator(".head-actions").getByText("导入文件").click()]);
  const response = page.waitForResponse(r => r.request().method() === "POST" && r.url().endsWith("/api/artifacts/import"));
  await picker.setFiles({ name: "预算与链接.xlsx", mimeType: mimeXlsx, buffer });
  return await response;
}

async function downloadFromMenu(page: Page, label: string) {
  await page.getByRole("button", { name: "文件", exact: true }).click();
  const [file] = await Promise.all([page.waitForEvent("download"), page.getByRole("menuitem", { name: label, exact: true }).click()]);
  return readFile(await file.path());
}

test("第三方 XLSX 严格模式明确拒绝，兼容模式显示可重开的导入报告并可下载原件", async ({ page, request }, info) => {
  const bytes = await readFile(externalBook);
  const rejected = await uploadBook(page, bytes, true);
  expect(rejected.ok()).toBeFalsy();
  expect((await rejected.json()).id).toBeUndefined();
  await expect(page.getByText(/strict 导入拒绝有损内容/)).toBeVisible();
  await expect(page.locator(".ss-grid")).toHaveCount(0);
  const accepted = await uploadBook(page, bytes, false);
  expect(accepted.ok()).toBeTruthy();
  const result = await accepted.json();
  try {
    const { warnings } = result;
    expect(warnings.length).toBeGreaterThan(0);
    expect(warnings.join(" ")).toContain("xl/styles.xml");
    expect(warnings.join(" ")).not.toContain("hyperlink");
    const report = page.getByRole("complementary", { name: "Excel 导入报告" });
    await expect(report).toContainText(warnings.length + " 项差异");
    await expect(report).toContainText("xl/styles.xml");
    await expect(cell(page, "3:1")).toHaveText("42");
    checkedControl("工作台", "工作台新建", "导入文件");
    checkedControl("工作台", "工作区设置 · 导入", "导入策略");
    await info.attach("xlsx-report.png", { body: await page.screenshot(), contentType: "image/png" });
    const download = async (label: string) => {
      const [file] = await Promise.all([page.waitForEvent("download"), report.getByText(label, { exact: true }).click()]);
      return readFile(await file.path());
    };
    expect((await download("下载原始文件")).equals(bytes)).toBeTruthy();
    checked("导入报告", "下载原始文件");
    const original = await download("下载导入报告");
    expect(original.toString().trim().split(/\r?\n/)).toEqual(warnings);
    await info.attach("xlsx-report.txt", { body: original, contentType: "text/plain" });
    checked("导入报告", "下载导入报告");
    await report.getByText("关闭报告").click();
    await expect(report).toBeHidden();
    checked("导入报告", "关闭报告");
    await page.setViewportSize({ width: 390, height: 540 });
    await page.getByRole("button", { name: "查看导入报告" }).click();
    await expect(report).toBeInViewport({ ratio: 1 });
    await expect(report).toContainText("xl/styles.xml");
    await info.attach("xlsx-narrow.png", { body: await page.screenshot({ animations: "disabled" }), contentType: "image/png" });
    checked("导入报告 · 已收起", "查看导入报告");
    await report.getByText("关闭报告").click();
    expect((await snapshot(request, result.id)).revision).toBe(1);
  } finally { await request.delete(base + "/" + result.id); }
});

test("从工作台导入带链接的公式，在公式栏改动上游数值，导出再严格导入保留提示与新结果", async ({ page, request }, info) => {
  const ids: string[] = [];
  const tips = ["采购清单", "原始单价", '预算 <含税> & "本季"'];
  const verify = async (bookId: string, price: number) => {
    const book = await snapshot(request, bookId);
    const [sheet, detail] = book.payload.data.sheets;
    for (const [index, suffix] of ["采购", "单价", "总额"].entries()) {
      const href = "https://example.org/预算?q=" + suffix + "&year=2026#本季";
      const attr = sheet.cells.find((c: CellModel) => c.row === index + 1 && c.column === 1).attrs;
      expect(attr).toEqual({ hyperlink: href, linkTooltip: tips[index] });
      const anchor = cell(page, (index + 1) + ":1").getByRole("link");
      await expect(anchor).toHaveAttribute("href", new URL(href).href);
      await expect(anchor).toHaveAttribute("title", tips[index] + "\n" + new URL(href).href);
    }
    await expect(cell(page, "1:2").getByRole("link")).toHaveCount(0);
    await expect(cell(page, "2:1")).toHaveText(String(price));
    await expect(cell(page, "3:1")).toHaveText(String(price * 2));
    await expect(cell(page, "2:2").getByRole("button")).toHaveAttribute("title", "二季度明细\n跳转到 O'Brien 明细!A2");
    expect(sheet.cells.find((c: CellModel) => c.row === 3 && c.column === 1).formula).toBe("=B3*2");
    expect(sheet.cells.find((c: CellModel) => c.row === 2 && c.column === 2).attrs.internalLink.sheetId).toBe(detail.id);
  };
  try {
    const first = await (await uploadBook(page, await readFile(externalBook), false)).json();
    ids.push(first.id);
    await page.getByText("关闭报告", { exact: true }).click();
    await verify(first.id, 21);
    const excel = "导出 Excel (.xlsx)";
    const initial = await downloadFromMenu(page, excel);
    await info.attach("before.xlsx", { body: initial, contentType: mimeXlsx });
    const second = await (await uploadBook(page, initial, true)).json();
    expect(second.warnings).toEqual([]);
    ids.push(second.id);
    await verify(second.id, 21);
    await expect(page.getByRole("complementary", { name: "Excel 导入报告" })).toHaveCount(0);
    await cell(page, "2:1").click();
    const input = page.getByLabel("公式栏", { exact: true });
    await expect(input).toHaveValue("21");
    await input.fill("25");
    await input.press("Enter");
    await expect(page.locator(".ss__status")).toHaveText("已同步 · revision 2");
    await verify(second.id, 25);
    checked("公式栏", "公式栏");
    await page.reload();
    await verify(second.id, 25);
    await cell(page, "3:1").click();
    await expect(input).toHaveValue("=B3*2");
    await page.keyboard.press("Control+k");
    await expect(dialog(page).getByLabel("链接提示")).toHaveValue(tips[2]);
    await info.attach("formula-tip.png", { body: await page.screenshot(), contentType: "image/png" });
    await save(page, "取消");
    const htmlLabel = "导出网页 (.html)";
    const html = await downloadFromMenu(page, htmlLabel);
    expect(html.toString()).toContain('title="预算 &lt;含税&gt; &amp; &quot;本季&quot;">50</a>');
    expect(html.toString()).toContain('title="二季度明细">查看明细</a>');
    checked("文件菜单", htmlLabel);
    await info.attach("link-check.html", { body: html, contentType: "text/html" });
    const next = await downloadFromMenu(page, excel);
    await info.attach("after.xlsx", { body: next, contentType: mimeXlsx });
    const third = await (await uploadBook(page, next, true)).json();
    expect(third.warnings).toEqual([]);
    ids.push(third.id);
    await verify(third.id, 25);
    checked("文件菜单", excel);
    await cell(page, "2:2").getByRole("button").click();
    await expect(cell(page, "1:0")).toHaveClass(/is-active/);
    await expect(cell(page, "1:0")).toHaveText("二季度");
  } finally {
    for (const id of ids) await request.delete(base + "/" + id);
  }
});

test("同名工作簿和工作表区域可区分，批量链接跳转及严格 XLSX 往返", async ({ request, page }) => {
  const { unzipSync, strFromU8, strToU8, zipSync } = await import("fflate");
  expect((await write(request, id, 1, { type: "createSheet", id: "detail", name: "明细" })).ok()).toBeTruthy();
  const archive = unzipSync(await (await request.get(base + "/" + id + "/export/xlsx")).body());
  const part = "xl/workbook.xml";
  archive[part] = strToU8(strFromU8(archive[part]).replace("</sheets>", `</sheets><definedNames>
    <definedName name="Budget">'明细'!$B$3:$C$4</definedName>
    <definedName name="Budget" localSheetId="0">'明细'!$E$6</definedName>
    </definedNames>`));
  const importFile = async (buffer: Buffer) => {
    const result = await request.post(base + "/import", { multipart: { mode: "strict", file: {
      name: "命名区域.xlsx", mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", buffer,
    } } });
    expect(result.ok(), await result.text()).toBeTruthy();
    return (await result.json()).id;
  };
  const source = await importFile(Buffer.from(zipSync(archive)));
  try {
    await page.goto("/?doc=" + source);
    await page.locator(".ss__sheet-tab").first().click();
    await selectAcross(page, "0:0", "0:1");
    await page.keyboard.press("Control+k");
    await mode(page).click();
    const named = dialog(page).getByLabel("命名区域", { exact: true });
    await named.selectOption({ label: "Budget（Sheet 1） · 明细!E6" });
    await expect(dialog(page).getByLabel("单元格或区域")).toHaveValue("E6");
    await named.selectOption({ label: "Budget（工作簿） · 明细!B3:C4" });
    await expect(dialog(page).getByLabel("单元格或区域")).toHaveValue("B3:C4");
    await save(page);
    await expect(jump(page)).toBeVisible();
    await expect.poll(() => snapshot(request, source)).toMatchObject({ revision: 2 });
    await jump(page).click();
    await expect(activeTab(page)).toContainText("明细");
    await expect(cell(page, "3:2")).toHaveClass(/is-selected/);
    const copy = await importFile(await (await request.get(base + "/" + source + "/export/xlsx")).body());
    try {
      const model = (await snapshot(request, copy)).payload.data;
      expect(model.metadata.namedRanges).toHaveLength(2);
      expect(model.sheets[0].cells).toHaveLength(2);
      for (const sourceCell of model.sheets[0].cells)
        expect(sourceCell.attrs.internalLink).toEqual({
          sheetId: model.sheets[1].id, range, namedRange: { name: "Budget", scopeSheetId: null },
        });
    } finally { await request.delete(base + "/" + copy); }
  } finally { await request.delete(base + "/" + source); }
});
