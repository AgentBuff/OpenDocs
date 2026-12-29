import { expect, test, type APIRequestContext, type Page } from "@playwright/test";
import { readFile, writeFile } from "node:fs/promises";
import { mediaPng } from "../support/mediaFixture.js";
import { checkedControl } from "../support/toolbarChecks.js";

const base = "http://127.0.0.1:8788/api/artifacts";
const png = { name: "示意图.png", mimeType: "image/png", buffer: mediaPng };
const file = { name: "样品说明.txt", mimeType: "text/plain", buffer: Buffer.from("样品说明\nA-37\n") };
const checked = (area: string, label: string) => checkedControl("表格", area, label);
const cell = (page: Page, row: number, col: number) => page.locator('[data-cell="' + row + ':' + col + '"]');
const button = (page: Page, name: string) => page.getByRole("button", { name, exact: true });
const bar = (page: Page) => page.getByRole("toolbar", { name: "插入", exact: true });
let id: string;
async function snapshot(request: APIRequestContext, artifact = id) {
  return (await (await request.get(base + "/" + artifact + "/snapshot")).json()).artifact;
}
async function saved(request: APIRequestContext, revision: number) {
  await expect.poll(async () => (await snapshot(request)).revision).toBe(revision);
  return (await snapshot(request)).payload.data.sheets[0].metadata.media;
}
async function send(request: APIRequestContext, revision: number, command: Record<string, unknown>, user?: string) {
  const transactionId = crypto.randomUUID();
  return request.post(base + "/" + id + "/transactions", {
    headers: { "if-match": '"' + revision + '"', "x-transaction-id": transactionId, ...(user ? { "x-oo-user": user } : {}) },
    data: { protocolVersion: 1, baseRevision: revision, transactionId, artifactId: id, origin: "local", actorId: "media",
      intentId: crypto.randomUUID(), commands: [{ typeId: "spreadsheet." + command.type, commandId: crypto.randomUUID(),
        payload: { sheetId: "sheet-1", ...command } }] },
  });
}
async function open(page: Page) {
  await page.goto("/?doc=" + id);
  await cell(page, 0, 0).click();
  await page.getByRole("tab", { name: "插入" }).click();
  await expect(bar(page).getByRole("button", { name: "图片", exact: true })).toBeEnabled();
}
async function pick(page: Page, name: string, context = false, source = name === "本地文件" ? file : png) {
  const chooser = page.waitForEvent("filechooser");
  if (context) {
    await page.getByRole("menuitem", { name: "插入", exact: true }).click();
    await page.getByRole("menuitem", { name, exact: true }).click();
  } else if (name === "本地文件") await button(page, name).click();
  else {
    await bar(page).getByRole("button", { name: "图片", exact: true }).click();
    await page.getByRole("menuitem", { name, exact: true }).click();
  }
  await (await chooser).setFiles(source);
}
async function download(page: Page, source: typeof file) {
  const pending = page.waitForEvent("download");
  await page.getByRole("link", { name: "下载原文件" }).click();
  const result = await pending;
  expect(result.suggestedFilename()).toBe(source.name);
  expect(await readFile(await result.path())).toEqual(source.buffer);
}
test.beforeEach(async ({ request }) => {
  id = (await (await request.post(base, { data: { kind: "spreadsheet", title: "样品记录" } })).json()).id;
});
test.afterEach(async ({ request }) => { await request.delete(base + "/" + id); });

test("图片和附件共存，保留数值和链接，预览、移动、转换、下载、删除、撤销、重做和历史副本", async ({ page, request }) => {
  expect((await send(request, 1, { type: "setCell", row: 0, column: 0, value: 42, attrs: { hyperlink: "https://example.org/" } })).ok()).toBeTruthy();
  await open(page);
  await pick(page, "单元格图片");
  const image = button(page, "查看单元格图片 A1");
  await expect(image.locator("img")).toHaveJSProperty("naturalWidth", 120);
  await expect(cell(page, 0, 0)).toContainText("42");
  await expect(cell(page, 0, 0).getByRole("link")).toHaveAttribute("href", "https://example.org/");
  const [first] = await saved(request, 3);
  expect(first.relationship).toBe("cellImage");
  checked("插入", "图片");
  checked("插入 · 图片", "单元格图片");
  await image.click();
  const dialog = page.getByRole("dialog");
  await expect(dialog).toContainText(png.name);
  await download(page, png);
  checked("图片预览", "下载原文件");
  await dialog.getByLabel("位置").fill("B2");
  await button(page, "移动").click();
  await saved(request, 4);
  await button(page, "查看单元格图片 B2").click();
  checked("图片预览", "位置");
  checked("图片预览", "移动");
  await button(page, "转为浮动图片").click();
  await saved(request, 5);
  await button(page, "浮动图片 B2").click();
  checked("图片预览", "转为浮动图片");
  await button(page, "转为单元格图片").click();
  await saved(request, 6);
  await button(page, "查看单元格图片 B2").click();
  await button(page, "关闭预览").click();
  await expect(dialog).toBeHidden();
  checked("图片预览", "关闭预览");
  await cell(page, 2, 1).click();
  await pick(page, "本地文件");
  const [, attachment] = await saved(request, 7);
  expect(attachment.relationship).toBe("attachment");
  await button(page, "查看附件 B3").click();
  await expect(dialog).toContainText(file.name);
  checked("插入", "本地文件");
  await download(page, file);
  checked("附件详情", "下载原文件");
  await dialog.getByLabel("位置").fill("B2");
  await button(page, "移动").click();
  await expect(dialog.getByRole("alert")).toContainText("已有");
  await dialog.getByLabel("位置").fill("C3");
  await button(page, "移动").click();
  await saved(request, 8);
  await button(page, "查看附件 C3").click();
  checked("附件详情", "位置");
  checked("附件详情", "移动");
  await button(page, "关闭预览").click();
  await expect(dialog).toBeHidden();
  checked("附件详情", "关闭预览");
  await button(page, "查看附件 C3").click();
  await button(page, "删除附件").click();
  expect(await saved(request, 9)).toHaveLength(1);
  checked("附件详情", "删除附件");
  expect((await request.delete(base + "/" + id + "/assets/" + attachment.target)).status()).toBe(400);
  await button(page, "撤销").click();
  await saved(request, 10);
  await expect(button(page, "查看附件 C3")).toBeVisible();
  await button(page, "重做").click();
  await saved(request, 11);
  await expect(button(page, "查看附件 C3")).toBeHidden();
  await button(page, "查看单元格图片 B2").click();
  await button(page, "删除图片").click();
  expect(await saved(request, 12)).toHaveLength(0);
  checked("图片预览", "删除图片");
  const copy = await request.post(base + "/" + id + "/revisions/8/copy", { headers: { "x-transaction-id": crypto.randomUUID() } });
  expect(copy.ok(), await copy.text()).toBeTruthy();
  const other = (await copy.json()).id;
  try {
    const sheet = (await snapshot(request, other)).payload.data.sheets[0];
    expect(sheet.metadata.media[0].id).not.toBe(first.id);
    expect(sheet.cells[0]).toMatchObject({ value: 42, attrs: { hyperlink: "https://example.org/" } });
    await page.goto("/?doc=" + other);
    await expect(button(page, "查看单元格图片 B2").locator("img")).toHaveJSProperty("naturalWidth", 120);
    await button(page, "查看附件 C3").click();
    await download(page, file);
  } finally { await request.delete(base + "/" + other); }
});

test("浮动图片拖动、缩放、键盘移动、刷新、工作表复制和严格 XLSX 往返", async ({ page, request }) => {
  await open(page);
  await cell(page, 1, 1).click();
  await pick(page, "浮动图片");
  const start = button(page, "浮动图片 B2");
  await expect(start.locator("img")).toHaveJSProperty("naturalWidth", 120);
  await saved(request, 2);
  await button(page, "放大").click();
  await expect(start).toHaveCSS("width", "330px");
  await button(page, "缩小").click();
  await expect(start).toHaveCSS("width", "300px");
  checked("插入 · 图片", "浮动图片");
  await page.getByRole("tab", { name: "视图", exact: true }).click();
  const visible = button(page, "显示浮动图片");
  await visible.click();
  await expect(start).toBeHidden();
  await cell(page, 2, 2).click();
  await visible.click();
  await expect(start).toBeVisible();
  expect((await snapshot(request)).revision).toBe(2);
  checked("视图", "显示浮动图片");
  const box = (await start.boundingBox())!;
  const row = box.height / 6, col = box.width / 3;
  async function drag(x: number, y: number) {
    await page.mouse.move(x, y);
    await page.mouse.down();
    await page.mouse.move(x + col, y + row * 2, { steps: 8 });
    await page.mouse.up();
  }
  await drag(box.x + 60, box.y + 30);
  expect((await saved(request, 3))[0].anchor).toMatchObject({ startColumn: 2, startRow: 3 });
  const next = button(page, "浮动图片 C4");
  const resized = (await next.boundingBox())!;
  await drag(resized.x + resized.width - 2, resized.y + resized.height - 2);
  expect((await saved(request, 4))[0].anchor).toEqual({ startColumn: 2, startRow: 3, endColumn: 5, endRow: 10 });
  await next.press("ArrowRight");
  await saved(request, 5);
  await button(page, "浮动图片 D4").press("Shift+ArrowUp");
  expect((await saved(request, 6))[0].anchor.endRow).toBe(9);
  await cell(page, 0, 0).click({ button: "right" });
  await pick(page, "单元格图片", true);
  await saved(request, 7);
  await expect(button(page, "查看单元格图片 A1")).toBeVisible();
  checked("右键插入", "单元格图片");
  await cell(page, 1, 0).click({ button: "right" });
  await pick(page, "本地文件", true);
  const original = await saved(request, 8);
  await expect(button(page, "查看附件 A2")).toContainText(file.name);
  checked("右键插入", "本地文件");
  await page.reload();
  await expect(button(page, "浮动图片 D4")).toHaveCSS("width", 4 * col + "px");
  await expect(button(page, "查看附件 A2")).toContainText(file.name);
  const sheets = page.locator(".ss__sheet-tab");
  await sheets.first().click({ button: "right" });
  await page.getByRole("menuitem", { name: "复制工作表" }).click();
  await expect(sheets).toHaveCount(2);
  await saved(request, 9);
  const second = (await snapshot(request)).payload.data.sheets[1].metadata.media;
  expect(second[0].id).not.toBe(original[0].id);
  expect(second[2].target).toBe(original[2].target);
  checked("工作表操作", "复制工作表");
  await button(page, "文件").click();
  const [exported] = await Promise.all([
    page.waitForEvent("download"),
    page.getByRole("menuitem", { name: "导出 Excel (.xlsx)", exact: true }).click(),
  ]);
  const body = await readFile(await exported.path());
  if (process.env.OO_MEDIA_SAMPLE_DIR) {
    await writeFile(process.env.OO_MEDIA_SAMPLE_DIR + "/media.xlsx", body);
    await page.getByRole("tab", { name: "插入" }).click();
    await page.screenshot({ path: process.env.OO_MEDIA_SAMPLE_DIR + "/media.png" });
  }
  const restored = await request.post(base + "/import", { multipart: { mode: "strict",
    file: { name: "图片.xlsx", mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", buffer: body } } });
  expect(restored.ok(), await restored.text()).toBeTruthy();
  const result = await restored.json();
  try {
    expect(result.warnings).toEqual([]);
    const workbook = (await snapshot(request, result.id)).payload.data;
    expect(workbook.sheets[0].metadata.media).toEqual(original);
    expect(workbook.sheets[1].metadata.media).toEqual(second);
    await page.goto("/?doc=" + result.id);
    await expect(button(page, "浮动图片 D4").locator("img")).toHaveJSProperty("naturalWidth", 120);
    await button(page, "查看附件 A2").click();
    await download(page, file);
    checked("文件菜单", "导出 Excel (.xlsx)");
  } finally { await request.delete(base + "/" + result.id); }
});

test("空白格和已链接单元格右键插入，附件与图片对读者只读，隐藏区域阻止资产访问", async ({ browser, page, request }) => {
  test.setTimeout(60000);
  test.skip(process.env.OO_TRUST_USER_HEADER !== "1", "需要多账号测试服务器");
  for (let row = 0; row < 3; row++) {
    const res = await send(request, row + 1, { type: "setCell", row, column: 0, value: "资料", attrs: { hyperlink: "https://example.org/" } });
    expect(res.ok()).toBeTruthy();
  }
  await open(page);
  for (const [row, label] of ["单元格图片", "本地文件", "浮动图片", "浮动图片"].entries()) {
    await cell(page, row, row === 3 ? 4 : 0).click({ button: "right" });
    await pick(page, label, true);
    const items = await saved(request, row + 5);
    expect(items[row]).toMatchObject({ relationship: ["cellImage", "attachment", "floatingImage", "floatingImage"][row],
      anchor: { startRow: row, startColumn: row === 3 ? 4 : 0 } });
    checked(row === 3 ? "右键插入" : "右键插入（已链接）", label);
  }
  const [image, attachment] = await saved(request, 8);
  const path = base + "/" + id;
  const user = "media-reader";
  const headers = { "x-oo-user": user };
  const resource = path + "/assets/" + attachment.target;
  expect([403, 404]).toContain((await request.get(resource, { headers })).status());
  expect((await request.put(path + "/collaborators/" + user, { data: { role: "viewer" } })).ok()).toBeTruthy();
  const reader = await browser.newPage({ extraHTTPHeaders: headers });
  try {
    await reader.goto(page.url() + "&shared=1");
    await expect(reader.getByLabel("只读表格")).toBeVisible();
    await expect(button(reader, "查看单元格图片 A1").locator("img")).toHaveJSProperty("naturalWidth", 120);
    for (const [trigger, area, label, sample] of [
      ["查看单元格图片 A1", "单元格图片操作", "单元格图片右键", png],
      ["查看附件 A2", "本地文件操作", "附件右键", file],
      ["浮动图片 A3", "浮动图片操作", "浮动图片右键", png],
    ] as const) {
      const menu = await mediaMenu(reader, trigger, area);
      await expect(menu.getByRole("menuitem")).toHaveText([sample === file ? "附件详情" : "预览图片", "下载原文件"]);
      await menuDownload(reader, sample, label);
      await expect(menu).toHaveCount(0);
    }
    expect((await snapshot(request)).revision).toBe(8);
    await button(reader, "浮动图片 A3").press("ArrowRight");
    await button(reader, "浮动图片 A3").click();
    await expect(reader.getByRole("dialog")).toBeVisible();
    await expect(button(reader, "删除图片")).toHaveCount(0);
    await expect(reader.getByRole("dialog").getByLabel("位置")).toHaveCount(0);
    await reader.keyboard.press("Escape");
    await expect(reader.getByRole("dialog")).toBeHidden();
    // Focusing a floating object can scroll the virtualized rows above it out of the DOM.
    await reader.locator(".ss-grid__viewport").evaluate(viewport => { viewport.scrollTop = 0; });
    await button(reader, "查看附件 A2").click();
    await expect(button(reader, "删除附件")).toHaveCount(0);
    await download(reader, file);
    expect((await send(request, 8, { type: "deleteMedia", mediaId: image.id }, user)).status()).toBe(403);
    const security = path + "/security";
    const changeCopy = async (allowCopy: boolean) => {
      const policy = await (await request.get(security)).json();
      expect((await request.put(security, { data: { ...policy, allowCopy } })).ok()).toBeTruthy();
      await reader.evaluate(() => window.dispatchEvent(new Event("focus")));
    };
    await changeCopy(false);
    await expect(reader.locator("html")).toHaveAttribute("data-restricted-viewer", /.+/);
    await expect(reader.getByRole("dialog").locator("a[download]")).toHaveCount(0);
    expect((await request.get(resource, { headers })).status()).toBe(403);
    await reader.keyboard.press("Escape");
    const restricted = await mediaMenu(reader, "查看单元格图片 A1", "单元格图片操作", true);
    await expect(restricted.getByRole("menuitem", { includeHidden: true })).toHaveText(["预览图片"]);
    await reader.keyboard.press("ArrowDown");
    await expect(option(reader, "预览图片")).toBeFocused();
    await reader.keyboard.press("Enter");
    await expect(reader.getByRole("dialog").locator("img")).toHaveJSProperty("naturalWidth", 120);
    await expect(reader.getByRole("dialog").locator("a[download]")).toHaveCount(0);
    await changeCopy(true);
    await download(reader, png);
    expect((await snapshot(request)).revision).toBe(8);
    expect((await request.put(path + "/collaborators/" + user, { data: { role: "editor" } })).ok()).toBeTruthy();
    expect((await request.put(path + "/spreadsheet-protections", { data: { expectedRevision: 8, expectedVersion: 0,
      rules: [{ sheetId: "sheet-1", range: { startColumn: 0, endColumn: 0, startRow: 0, endRow: 1 }, defaultAccess: "hidden", members: {} }] } })).ok()).toBeTruthy();
    for (const url of [resource, path + "/assets", path + "/export/xlsx?version=8"]) {
      expect((await request.get(url, { headers })).status(), url).toBe(403);
    }
    const filtered = await request.get(path + "/export/xlsx", { headers });
    expect(filtered.status()).toBe(200);
    const bytes = await filtered.body();
    expect(bytes.includes(Buffer.from("xl/media/"))).toBe(false);
    const imported = await request.post(base + "/import", { multipart: { mode: "strict",
      file: { name: "可见区域.xlsx", mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", buffer: bytes } } });
    expect(imported.ok(), await imported.text()).toBeTruthy();
    const copy = (await imported.json()).id;
    try {
      const data = (await snapshot(request, copy)).payload.data.sheets[0];
      expect(data.metadata.media).toEqual([]);
      expect(data.cells.map((c: {row: number}) => c.row)).toEqual([2]);
      expect((await (await request.get(base + "/" + copy + "/assets")).json()).assets).toEqual([]);
    } finally { await request.delete(base + "/" + copy); }
    const masked = await request.get(path + "/snapshot", { headers });
    expect(masked.ok()).toBeTruthy();
    expect(await masked.text()).not.toContain(attachment.target);
    expect((await send(request, 8, { type: "upsertMedia", media: image }, user)).status()).toBe(403);
    await reader.reload();
    await reader.getByRole("tab", { name: "插入" }).click();
    await expect(bar(reader).getByRole("button", { name: "图片", exact: true })).toBeDisabled();
    await expect(button(reader, "本地文件")).toBeDisabled();
    await expect(reader.locator(".ss-floating,.ss-inline-media")).toHaveCount(0);
    expect((await snapshot(request)).revision).toBe(8);
  } finally { await reader.close(); }
});

test("损坏图片、无效资产、伪造类型和并发修改不覆盖文件，清除过期上传", async ({ page, request }) => {
  await open(page);
  await pick(page, "单元格图片", false, { ...png, buffer: Buffer.from("bad") });
  await expect(page.getByText(/无法读取图片/)).toBeVisible();
  const assets = base + "/" + id + "/assets";
  const hold = Promise.withResolvers<void>();
  const uploaded = Promise.withResolvers<void>();
  await page.route("**/artifacts/" + id + "/assets", async route => {
    if (route.request().method() !== "POST") return route.continue();
    const response = await route.fetch();
    uploaded.resolve();
    await hold.promise;
    await route.fulfill({ response });
  });
  await pick(page, "本地文件");
  await uploaded.promise;
  try {
    await cell(page, 1, 1).dblclick();
    await page.keyboard.type("123");
    await page.keyboard.press("Enter");
    await saved(request, 2);
  } finally { hold.resolve(); }
  await expect(page.getByText(/上传期间表格已更改/)).toBeVisible();
  await expect.poll(async () => (await (await request.get(assets)).json()).assets.length).toBe(0);
  const asset = await (await request.post(assets, { multipart: { file } })).json();
  for (const target of ["missing", asset.assetId]) {
    const forged = await send(request, 2, { type: "upsertMedia", media: { id: "bad", relationship: "cellImage",
      contentType: "image/png", target, anchor: { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 } } });
    expect(forged.status(), await forged.text()).toBe(400);
    expect((await forged.json()).error).toBe("文件资源不存在或类型与上传记录不一致");
  }
  expect((await snapshot(request)).revision).toBe(2);
  expect((await request.delete(assets + "/" + asset.assetId)).ok()).toBeTruthy();
  await cell(page, 0, 0).click();
  await pick(page, "单元格图片");
  const [image] = await saved(request, 3);
  expect(image).toMatchObject({ relationship: "cellImage", anchor: { startRow: 0, startColumn: 0 } });
  await cell(page, 0, 2).click();
  await pick(page, "本地文件");
  const [same, inserted] = await saved(request, 4);
  expect(same).toEqual(image);
  expect(inserted).toMatchObject({ relationship: "attachment", anchor: { startRow: 0, startColumn: 2 } });
  expect((await (await request.get(assets)).json()).assets).toHaveLength(2);
  checked("插入 · 图片", "单元格图片");
  checked("插入", "本地文件");
});

test("开始和数据两处排序让仅含图片或附件的列跟随相应记录", async ({ page, request }) => {
  for (const row of [0, 1]) {
    expect((await send(request, row + 1, { type: "setCell", row, column: 0, value: 2 - row })).ok()).toBeTruthy();
  }
  await open(page);
  await cell(page, 0, 1).click();
  await pick(page, "本地文件");
  await saved(request, 4);
  await cell(page, 1, 1).click();
  await pick(page, "单元格图片");
  await saved(request, 5);
  let revision = 5;
  for (const area of ["开始", "数据"]) {
    await page.getByRole("tab", { name: area, exact: true }).click();
    const ribbon = page.getByRole("toolbar", { name: area, exact: true });
    for (const direction of ["升序", "降序"]) {
      await cell(page, 0, 0).click();
      if (area === "开始") {
        await ribbon.getByRole("button", { name: "排序", exact: true }).click();
        await page.getByRole("menuitem", { name: direction, exact: true }).click();
      } else await ribbon.getByRole("button", { name: direction, exact: true }).click();
      const [attachment, image] = await saved(request, ++revision);
      const first = direction === "升序" ? 1 : 2;
      expect(image.anchor.startRow).toBe(first - 1);
      expect(attachment.anchor.startRow).toBe(2 - first);
      await expect(cell(page, 0, 0)).toHaveText(String(first));
      await expect(button(page, "查看单元格图片 B" + first)).toBeVisible();
      await expect(button(page, "查看附件 B" + (3 - first))).toContainText(file.name);
      checked(area === "开始" ? "开始 · 排序" : area, direction);
      if (area === "开始") checked("开始", "排序");
    }
  }
  await button(page, "撤销").click();
  const [fileAfterUndo, imageAfterUndo] = await saved(request, ++revision);
  expect([fileAfterUndo.anchor.startRow, imageAfterUndo.anchor.startRow]).toEqual([1, 0]);
  await page.reload();
  await expect(cell(page, 0, 0)).toHaveText("1");
  await expect(button(page, "查看单元格图片 B1").locator("img")).toHaveJSProperty("naturalWidth", 120);
  await mediaMenu(page, "查看附件 B2", "本地文件操作");
  await menuDownload(page, file, "附件右键");
  expect((await snapshot(request)).revision).toBe(revision);
});

async function mediaMenu(page: Page, trigger: string, area: string, keyboard = false) {
  const target = button(page, trigger);
  if (keyboard) await target.press("Shift+F10");
  else await target.click({ button: "right" });
  const menu = page.getByRole("menu", { name: area });
  await expect(menu.getByRole("menuitem").first()).toBeFocused();
  return menu;
}
const option = (page: Page, name: string) => page.getByRole("menuitem", { name, exact: true });
async function menuDownload(page: Page, source: typeof file, area: string) {
  const pending = page.waitForEvent("download");
  await option(page, "下载原文件").click();
  const result = await pending;
  expect(result.suggestedFilename()).toBe(source.name);
  expect(await readFile(await result.path())).toEqual(source.buffer);
  checked(area, "下载原文件");
}

test("图片右键与键盘菜单复制为独立浮动图片，移动、撤销、重做、转换和删除不改变原文件", async ({ page, request }) => {
  await open(page);
  await pick(page, "单元格图片");
  const [original] = await saved(request, 2);
  const image = "查看单元格图片 A1";
  const openImage = (keyboard = false) => mediaMenu(page, image, "单元格图片操作", keyboard);
  const floating = (ref: string) => mediaMenu(page, "浮动图片 " + ref, "浮动图片操作");
  const dialog = page.getByRole("dialog", { name: "图片预览" });
  const menu = await openImage(true);
  await page.keyboard.press("ArrowUp");
  await expect(option(page, "删除图片")).toBeFocused();
  await page.keyboard.press("Home");
  await page.keyboard.press("Enter");
  await expect(dialog.locator("img")).toHaveJSProperty("naturalWidth", 120);
  checked("单元格图片右键", "预览图片");
  await page.keyboard.press("Escape");
  await expect(dialog).toBeHidden();
  await openImage();
  await menuDownload(page, png, "单元格图片右键");
  await openImage();
  await option(page, "单元格操作").click();
  await expect(page.getByRole("menu", { name: "单元格菜单" })).toBeVisible();
  checked("单元格图片右键", "单元格操作");
  await page.keyboard.press("Escape");
  await openImage();
  await page.setViewportSize({ width: 420, height: 340 });
  await expect(menu).toBeInViewport({ ratio: 1 });
  await page.keyboard.press("Escape");
  await expect(menu).toHaveCount(0);
  await expect(button(page, image)).toBeFocused();
  await page.setViewportSize({ width: 1440, height: 960 });
  await openImage(true);
  if (process.env.OO_MEDIA_SAMPLE_DIR) await page.screenshot({ path: process.env.OO_MEDIA_SAMPLE_DIR + "/menu.png" });
  await page.keyboard.press("ArrowDown");
  await expect(option(page, "复制图片")).toBeFocused();
  await page.keyboard.press("Enter");
  const [source, copy] = await saved(request, 3);
  expect(source).toEqual(original);
  expect(copy).toMatchObject({ relationship: "floatingImage", target: source.target,
    anchor: { startRow: 1, startColumn: 1, endRow: 6, endColumn: 3 } });
  expect(copy.id).not.toBe(original.id);
  checked("单元格图片右键", "复制图片");
  await button(page, "浮动图片 B2").press("ArrowRight");
  const moved = await saved(request, 4);
  expect(moved[0]).toEqual(original);
  expect(moved[1].anchor.startColumn).toBe(2);
  await button(page, "撤销").click();
  expect(await saved(request, 5)).toEqual([original, copy]);
  await button(page, "撤销").click();
  expect(await saved(request, 6)).toEqual([original]);
  await button(page, "重做").click();
  expect(await saved(request, 7)).toEqual([original, copy]);
  await page.reload();
  await floating("B2");
  await option(page, "预览图片").click();
  await expect(dialog.locator("img")).toHaveJSProperty("naturalWidth", 120);
  checked("浮动图片右键", "预览图片");
  await page.keyboard.press("Escape");
  await floating("B2");
  await menuDownload(page, png, "浮动图片右键");
  await floating("B2");
  await option(page, "复制图片").click();
  const copies = await saved(request, 8);
  expect(copies.slice(0, 2)).toEqual([original, copy]);
  expect(copies[2]).toMatchObject({ relationship: "floatingImage", target: source.target,
    anchor: { startRow: 2, startColumn: 2, endRow: 7, endColumn: 4 } });
  expect(new Set(copies.map((item: { id: string }) => item.id)).size).toBe(3);
  checked("浮动图片右键", "复制图片");
  expect((await (await request.get(base + "/" + id + "/assets")).json()).assets).toHaveLength(1);
  await floating("C3");
  await option(page, "删除图片").click();
  expect(await saved(request, 9)).toEqual([original, copy]);
  checked("浮动图片右键", "删除图片");
  await floating("B2");
  await option(page, "转为单元格图片").click();
  expect((await saved(request, 10))[1]).toMatchObject({ id: copy.id, relationship: "cellImage", anchor: { endColumn: 1, endRow: 1 } });
  checked("浮动图片右键", "转为单元格图片");
  await mediaMenu(page, "查看单元格图片 B2", "单元格图片操作");
  await option(page, "转为浮动图片").click();
  expect(await saved(request, 11)).toEqual([original, copy]);
  checked("单元格图片右键", "转为浮动图片");
  await openImage();
  await option(page, "删除图片").click();
  expect(await saved(request, 12)).toEqual([copy]);
  await page.reload();
  await expect(button(page, "浮动图片 B2").locator("img")).toHaveJSProperty("naturalWidth", 120);
  checked("单元格图片右键", "删除图片");
});

test("插入附件时换选区不会重定向，右键可进入原单元格菜单，附件详情、下载和删除可用", async ({ page, request }) => {
  await open(page);
  const hold = Promise.withResolvers<void>();
  const uploading = Promise.withResolvers<void>();
  await page.route("**/artifacts/" + id + "/assets", async route => {
    if (route.request().method() !== "POST") return route.continue();
    uploading.resolve();
    await hold.promise;
    await route.continue();
  });
  await pick(page, "本地文件");
  await uploading.promise;
  try {
    await expect(button(page, "本地文件")).toBeDisabled();
    await cell(page, 0, 1).click();
    await cell(page, 1, 1).click({ modifiers: ["Shift"] });
    await expect(page.getByText("选区 B1:B2", { exact: true })).toBeVisible();
  } finally { hold.resolve(); }
  const [original] = await saved(request, 2);
  expect(original).toMatchObject({ relationship: "attachment", anchor: { startRow: 0, startColumn: 0 } });
  await expect(page.getByText("选区 B1:B2", { exact: true })).toBeVisible();
  const target = button(page, "查看附件 A1");
  await expect(target).toContainText(file.name);
  checked("插入", "本地文件");
  const show = () => mediaMenu(page, "查看附件 A1", "本地文件操作", true);
  await show();
  await option(page, "单元格操作").click();
  await expect(page.getByRole("menu", { name: "单元格菜单" })).toBeVisible();
  await expect(page.getByText("选区 B1:B2", { exact: true })).toHaveCount(0);
  checked("附件右键", "单元格操作");
  await page.keyboard.press("Escape");
  await show();
  await option(page, "附件详情").click();
  await expect(page.getByRole("dialog", { name: "附件详情" })).toContainText(file.name);
  checked("附件右键", "附件详情");
  await page.keyboard.press("Escape");
  await show();
  await menuDownload(page, file, "附件右键");
  await show();
  await page.keyboard.press("End");
  await expect(option(page, "删除附件")).toBeFocused();
  await page.keyboard.press("Enter");
  expect(await saved(request, 3)).toEqual([]);
  await expect(target).toHaveCount(0);
  checked("附件右键", "删除附件");
  await button(page, "撤销").click();
  expect(await saved(request, 4)).toEqual([original]);
});

test("浮动图片转入已有附件的单元格时保留两份原件，远端删除后关闭旧菜单", async ({ page, request }) => {
  await open(page);
  await pick(page, "本地文件");
  await saved(request, 2);
  await pick(page, "浮动图片");
  const [attachment, image] = await saved(request, 3);
  const menu = await mediaMenu(page, "浮动图片 A1", "浮动图片操作");
  await option(page, "转为单元格图片").click();
  await expect(menu.getByRole("alert")).toContainText("目标位置");
  expect(await saved(request, 3)).toEqual([attachment, image]);
  expect((await send(request, 3, { type: "deleteMedia", mediaId: image.id })).ok()).toBeTruthy();
  await expect(menu).toHaveCount(0);
  await expect(button(page, "浮动图片 A1")).toHaveCount(0);
  await expect(button(page, "查看附件 A1")).toContainText(file.name);
  expect(await saved(request, 4)).toEqual([attachment]);
});

test("从同一单元格连续复制两次后严格导入，三个图片对象共用原文件且位置不同", async ({ page, request }) => {
  await open(page);
  await pick(page, "单元格图片");
  await saved(request, 2);
  for (const version of [3, 4]) {
    await mediaMenu(page, "查看单元格图片 A1", "单元格图片操作");
    await option(page, "复制图片").click();
    await saved(request, version);
  }
  const items = await saved(request, 4);
  expect(items).toMatchObject([
    { relationship: "cellImage", anchor: { startRow: 0, startColumn: 0 } },
    { relationship: "floatingImage", anchor: { startRow: 1, startColumn: 1 } },
    { relationship: "floatingImage", anchor: { startRow: 2, startColumn: 2 } },
  ]);
  await button(page, "文件").click();
  const [exported] = await Promise.all([
    page.waitForEvent("download"),
    option(page, "导出 Excel (.xlsx)").click(),
  ]);
  const bytes = await readFile(await exported.path());
  if (process.env.OO_MEDIA_SAMPLE_DIR) await writeFile(process.env.OO_MEDIA_SAMPLE_DIR + "/copies.xlsx", bytes);
  const response = await request.post(base + "/import", { multipart: { mode: "strict",
    file: { name: "图片副本.xlsx", mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", buffer: bytes } } });
  expect(response.ok(), await response.text()).toBeTruthy();
  const imported = await response.json();
  try {
    expect(imported.warnings).toEqual([]);
    const savedItems = (await snapshot(request, imported.id)).payload.data.sheets[0].metadata.media;
    expect(savedItems).toEqual(items);
    expect(new Set(savedItems.map((item: { id: string }) => item.id)).size).toBe(3);
    const assets = (await (await request.get(base + "/" + imported.id + "/assets")).json()).assets;
    expect(assets).toHaveLength(1);
    for (const item of savedItems) expect(item.target).toBe(assets[0].assetId);
    expect(await (await request.get(base + "/" + imported.id + "/assets/" + assets[0].assetId)).body()).toEqual(png.buffer);
    checked("单元格图片右键", "复制图片");
    checked("文件菜单", "导出 Excel (.xlsx)");
  } finally { await request.delete(base + "/" + imported.id); }
});

test("图片菜单在无关更新后保持可用，远端移动原图后立即失效", async ({ page, request }) => {
  await open(page);
  await pick(page, "单元格图片");
  const [image] = await saved(request, 2);
  const menu = await mediaMenu(page, "查看单元格图片 A1", "单元格图片操作");
  expect((await send(request, 2, { type: "setCell", row: 0, column: 1, value: "异地备注" })).ok()).toBeTruthy();
  await expect(cell(page, 0, 1)).toContainText("异地备注");
  await expect(menu).toBeVisible({ timeout: 2000 });
  await expect(option(page, "预览图片")).toBeFocused();
  const moved = { ...image, anchor: { ...image.anchor, startRow: 1, endRow: 1 } };
  expect((await send(request, 3, { type: "upsertMedia", media: moved })).ok()).toBeTruthy();
  await expect(button(page, "查看单元格图片 A2")).toBeVisible();
  await expect(menu).toHaveCount(0);
  await expect(button(page, "查看单元格图片 A1")).toHaveCount(0);
  expect(await saved(request, 4)).toEqual([moved]);
});
