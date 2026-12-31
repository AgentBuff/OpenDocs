import { expect, test, type APIRequestContext, type Page } from "@playwright/test";
import { readXlsxSheets } from "./support/workbookExport.js";
import { readFile, writeFile } from "node:fs/promises";
import { randomUUID } from "node:crypto";
import { checkedControl, checkedGuard } from "./support/toolbarChecks.js";

import { sheetHeaders, sheetSession } from "./support/sheetIdentity.js";

const api = "http://127.0.0.1:8788/api/artifacts";
const sheetId = "sheet-1";
const root = (id: string) => api + "/" + id;
const windowPath = "/projection/spreadsheet?sheetId=sheet-1&startRow=0&endRow=6&startColumn=0&endColumn=8";
const cell = (p: Page, r: number, c: number) => p.locator('[data-cell="' + r + ":" + c + '"]');
const value = (row: number, column: number, v: unknown) => ({ type: "setCell", sheetId, row, column, value: v });
const formula = (row: number, column: number, s: string) => ({ ...value(row, column, null), formula: s });
async function save(
  request: APIRequestContext,
  id: string,
  baseRevision: number,
  inputs: Record<string, unknown>[],
) {
  const transactionId = randomUUID();
  const res = await request.post(root(id) + "/transactions", {
    headers: { "If-Match": '"' + baseRevision + '"', "x-transaction-id": transactionId },
    data: {
      protocolVersion: 1,
      transactionId,
      intentId: randomUUID(),
      artifactId: id,
      actorId: "range-tests",
      origin: "local",
      baseRevision,
      commands: inputs.map((payload) => ({
        typeId: "spreadsheet." + payload.type,
        commandId: randomUUID(),
        payload,
      })),
    },
  });
  expect(res.ok(), await res.text()).toBeTruthy();
}
const ids: string[] = [];
async function create(request: APIRequestContext, title: string) {
  const response = await request.post(api, { data: { kind: "spreadsheet", title } });
  expect(response.ok()).toBe(true);
  const id: string = (await response.json()).id;
  ids.push(id);
  return id;
}
test.afterEach(async ({ request }) => {
  for (const id of ids.splice(0)) await request.delete(root(id));
});

test("跨文件引用选择区域、展开数值、自动更新、断网失效、重开和导出", async ({ page, request }, info) => {
  test.setTimeout(90000);
  const source = await create(request, "华东销售明细");
  const dest = await create(request, "季度汇总");
  const d = root(dest);
  await save(request, source, 1, [
    { type: "renameSheet", sheetId, name: "一月 销售" },
    value(0, 0, "宁波"),
    value(0, 1, 125),
    value(1, 0, "杭州"),
    formula(1, 1, "=B1*2"),
  ]);
  await save(request, dest, 1, [
    formula(0, 3, "=SUM(B1:B2)"),
    formula(1, 3, '=SUM(IMPORTRANGE("' + source + '","B1:B2"))'),
  ]);
  await page.goto("/?doc=" + dest);
  await cell(page, 0, 0).click();
  await page.getByRole("tab", { name: "公式", exact: true }).click();
  await page.getByRole("button", { name: "查找与引用", exact: true }).click();
  await page.locator(".ssr__fn-option").getByText("IMPORTRANGE", { exact: true }).click();
  const field = page.getByRole("textbox", { name: "公式栏", exact: true });
  const open = page.getByRole("button", { name: "选择源表格" });
  const dlg = page.getByRole("dialog", { name: "跨文件引用" });
  await open.click();
  await dlg.getByRole("button", { name: "取消" }).click();
  await expect(field).toBeFocused();
  await expect(field).toHaveValue("=IMPORTRANGE(");
  await open.click();
  await dlg.getByLabel("源表格", { exact: true }).selectOption(source);
  const sheets = dlg.getByLabel("源工作表");
  await sheets.selectOption({ label: "一月 销售" });
  const input = dlg.getByLabel("引用区域");
  const insert = dlg.getByRole("button", { name: "填入公式" });
  for (const bad of ["C3:A1", "A0", "A1:Z1000", "XFE2"]) {
    await input.fill(bad);
    await expect(insert).toBeDisabled();
    await insert.evaluate((button: HTMLButtonElement) => button.click());
    await expect(dlg).toBeVisible();
    await expect(field).toHaveValue("=IMPORTRANGE(");
  }
  await input.fill("A:B");
  await expect(dlg.getByRole("status")).toContainText("整列引用 2 列");
  await expect(insert).toBeEnabled();
  await input.fill("a1:b2");
  await expect(dlg.getByRole("status")).toContainText("2 行 × 2 列");
  await page.screenshot({ path: info.outputPath("picker.png") });
  await insert.click();
  await expect(field).toHaveValue('=IMPORTRANGE("' + source + '", "\'一月 销售\'!A1:B2")');
  const tx = page.waitForResponse((r) => r.url().endsWith("/" + dest + "/transactions"));
  await field.press("Enter");
  expect((await tx).ok()).toBeTruthy();
  await expect(cell(page, 0, 0)).toHaveText("宁波");
  await expect(cell(page, 1, 0)).toHaveText("杭州");
  await expect(cell(page, 1, 1)).toHaveText("250");
  for (const row of [0, 1]) await expect(cell(page, row, 3)).toHaveText("375");
  const snapshot = async () => (await (await request.get(d + "/snapshot")).json()).artifact;
  const before = await snapshot();
  expect(before.revision).toBe(3);
  expect(before.payload.data.sheets[0].cells).toHaveLength(3);
  expect(JSON.stringify(before)).not.toContain("宁波");
  await save(request, source, 2, [value(0, 1, 162)]);
  await expect(cell(page, 1, 1)).toHaveText("324", { timeout: 13000 });
  for (const row of [0, 1]) await expect(cell(page, row, 3)).toHaveText("486");
  await page.screenshot({ path: info.outputPath("results.png") });
  for (const kind of ["tsv", "csv", "html"]) {
    const data = await (await request.get(d + "/export/" + kind)).text();
    for (const token of ["宁波", "杭州", "324", "486"]) expect(data).toContain(token);
  }
  for (const valuesOnly of [false, true]) {
    const response = await request.get(d + "/export/xlsx" + (valuesOnly ? "?valuesOnly=true" : ""));
    expect(response.ok()).toBe(true);
    expect(response.headers()["cache-control"]).toContain("no-store");
    const bytes = await response.body();
    await writeFile(info.outputPath(valuesOnly ? "linked-values.xlsx" : "linked-formulas.xlsx"), bytes);
    const [sheet] = await readXlsxSheets(request, bytes);
    if (valuesOnly) {
      expect(sheet.cells.map(c => c.value)).toEqual(["宁波", 162, 486, "杭州", 324, 486]);
      expect(sheet.cells.every(c => !c.formula)).toBe(true);
    } else {
      expect(sheet.cells).toHaveLength(3);
      expect(sheet.cells.every(c => !!c.formula && c.value == null)).toBe(true);
    }
  }
  expect(await snapshot()).toEqual(before);
  await page.context().setOffline(true);
  try {
    await expect(cell(page, 0, 0)).toHaveText("#REF!");
    await expect(cell(page, 1, 1)).toHaveText("");
  } finally {
    await page.context().setOffline(false);
  }
  await expect(cell(page, 1, 1)).toHaveText("324");
  await page.reload();
  await expect(cell(page, 1, 1)).toHaveText("324");
  expect(await snapshot()).toEqual(before);
  await save(request, dest, 3, [value(1, 1, "已占用")]);
  await page.reload();
  await expect(cell(page, 0, 0)).toHaveText("#REF!");
  await expect(cell(page, 1, 1)).toHaveText("已占用");
  await expect(cell(page, 0, 1)).toHaveText("");
  for (const label of ["选择源表格", "源表格", "源工作表", "引用区域", "取消", "填入公式"])
    checkedControl("表格", "跨文件引用", label);
  checkedControl("表格", "公式 · 查找与引用", "IMPORTRANGE");
  checkedGuard("表格", "跨文件引用", "填入公式");
});

test("不同账号逐层检查复制权限、隐藏区域、撤权、删除与循环引用", async ({ request, browser, page }) => {
  test.skip(!process.env.SHEET_TEST_KEY && process.env.OO_TRUST_USER_HEADER !== "1", "需要本地多账号测试环境");
  test.setTimeout(90000);
  const source = await create(request, "成本");
  const middle = await create(request, "中间表");
  const dest = await create(request, "跨文件权限");
  const d = root(dest),
    s = root(source);
  const headers = process.env.SHEET_TEST_KEY ? sheetHeaders("range-window-viewer") : { "x-oo-user": "range-window-viewer" };
  const grant = async (id: string) =>
    expect((await request.put(root(id) + "/collaborators/range-window-viewer", { data: { role: "viewer" } })).ok()).toBe(
      true,
    );
  const get = async (id: string, peer = true) => {
    const r = await request.get(root(id) + windowPath, {
      headers: { ...(peer ? headers : {}), "If-None-Match": '"2"' },
    });
    expect(r.status()).toBe(200);
    expect(r.headers()["cache-control"]).toContain("no-store");
    expect(r.headers()["etag"]).toBeUndefined();
    return (await r.json()).data.values;
  };
  await save(request, source, 1, [value(0, 0, 7123), value(0, 1, 8612)]);
  await save(request, middle, 1, [formula(0, 0, '=IMPORTRANGE("' + source + '","A1")')]);
  await save(request, dest, 1, [
    value(3, 0, "https://example.test/?doc=" + source + "&shared=1"),
    value(3, 1, "A1"),
    formula(0, 0, "=IMPORTRANGE(A4,B4)"),
    formula(1, 0, '=SUM(IMPORTRANGE(CONCAT(A4,""),"A"&":A"))'),
    formula(0, 1, '=IMPORTRANGE("' + source + '","B1")'),
    formula(0, 2, "=IFERROR(A1+1,0)"),
    formula(1, 4, '=IFERROR(FILTER(IMPORTRANGE(A4,"A1:B1"),IMPORTRANGE(A4,"A1:B1")>0),"不可读取")'),
    formula(0, 4, '=XLOOKUP(B1,IMPORTRANGE(A4,"B1:B1"),IMPORTRANGE(A4,"A1:B1"),"缺失")'),
    formula(0, 3, '=IMPORTRANGE("' + middle + '","A1")'),
  ]);
  await grant(dest);
  await grant(middle);
  const peer = await browser.newPage(process.env.SHEET_TEST_KEY ? sheetSession("range-window-viewer") : { extraHTTPHeaders: headers });
  try {
    await page.goto("/?doc=" + dest);
    await peer.goto("/?doc=" + dest + "&shared=1");
    await expect(cell(page, 0, 0)).toHaveText("7123");
    await expect(cell(page, 1, 0)).toHaveText("7123");
    await expect(cell(peer, 0, 0)).toHaveText("#REF!");
    await expect(cell(peer, 0, 2)).toHaveText("0");
    await expect(cell(peer, 0, 3)).toHaveText("#REF!");
    await expect(cell(peer, 1, 4)).toHaveText("不可读取");
    await grant(source);
    await expect(cell(peer, 1, 5)).toHaveText("8612", { timeout: 14000 });
    await expect(cell(peer, 1, 4)).toHaveText("7123");
    await expect(cell(peer, 1, 0)).toHaveText("7123", { timeout: 14000 });
    for (const [i, t] of ["7123", "8612", "7124", "7123", "7123", "8612"].entries())
      await expect(cell(peer, 0, i)).toHaveText(t, { timeout: 14000 });
    const protect = async (id: string, expectedVersion: number, hide: boolean) => {
      const range = { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 };
      const r = await request.put(root(id) + "/spreadsheet-protections", {
        data: {
          expectedVersion,
          expectedRevision: 2,
          rules: hide ? [{ sheetId, range, defaultAccess: "hidden", members: {} }] : [],
        },
      });
      expect(r.ok(), await r.text()).toBe(true);
    };
    const peerValues = async () => {
      const res = await request.get(d + "/export/xlsx?valuesOnly=true", { headers });
      expect(res.ok()).toBe(true);
      const [sheet] = await readXlsxSheets(request, await res.body());
      expect(sheet.cells.every(c => !c.formula)).toBe(true);
      return sheet.cells.filter(c => c.row === 0).map(c => c.value);
    };
    expect(await peerValues()).toEqual([7123, 8612, 7124, 7123, 7123, 8612]);
    await protect(source, 0, true);
    await expect(cell(peer, 1, 0)).toHaveText("#REF!", { timeout: 14000 });
    expect(await peerValues()).toEqual(["#REF!", 8612, 0, "#REF!", "#REF!"]);
    await expect(cell(peer, 0, 0)).toHaveText("#REF!", { timeout: 14000 });
    await expect(cell(peer, 0, 1)).toHaveText("8612");
    await expect(cell(peer, 0, 3)).toHaveText("#REF!");
    await expect(cell(peer, 0, 4)).toHaveText("#REF!");
    await expect(cell(peer, 0, 5)).toHaveText("");
    await expect(cell(page, 0, 5)).toHaveText("8612");
    const masked = await get(dest);
    expect(masked["0:5"]).toBeUndefined();
    expect(masked["1:5"]).toBeUndefined();
    await expect(cell(peer, 1, 4)).toHaveText("不可读取");
    await expect(cell(peer, 1, 5)).toHaveText("");
    await expect(cell(page, 1, 5)).toHaveText("8612");
    expect(JSON.stringify(masked)).not.toContain("7123");
    expect(masked["0:1"].value).toBe(8612);
    await protect(source, 1, false);
    const security = await (await request.get(s + "/security")).json();
    expect((await request.put(s + "/security", { data: { ...security, allowCopy: false } })).ok()).toBe(true);
    expect((await get(dest))["0:1"].value.code).toBe("invalidReference");
    expect((await get(dest, false))["0:1"].value).toBe(8612);
    expect(await peerValues()).toEqual(["#REF!", "#REF!", 0, "#REF!", "#REF!"]);
    const settings = await (await request.get(s + "/security")).json();
    expect((await request.put(s + "/security", { data: { ...settings, allowCopy: true } })).ok()).toBe(true);
    await expect(cell(peer, 0, 0)).toHaveText("7123", { timeout: 14000 });
    await expect(cell(peer, 0, 5)).toHaveText("8612", { timeout: 14000 });
    await expect(cell(peer, 1, 5)).toHaveText("8612", { timeout: 14000 });
    expect((await request.delete(s + "/collaborators/range-window-viewer")).ok()).toBe(true);
    await expect(cell(peer, 0, 0)).toHaveText("#REF!", { timeout: 14000 });
    await expect(cell(peer, 0, 3)).toHaveText("#REF!");
    await expect(cell(page, 0, 0)).toHaveText("7123");
    await expect(cell(peer, 0, 5)).toHaveText("");
    expect(await peerValues()).toEqual(["#REF!", "#REF!", 0, "#REF!", "#REF!"]);
    await expect(cell(peer, 1, 4)).toHaveText("不可读取");
    await expect(cell(peer, 1, 5)).toHaveText("");
    for (const fmt of ["csv", "tsv", "html"]) {
      const res = await request.get(d + "/export/" + fmt, { headers });
      expect(res.ok()).toBe(true);
      const text = await res.text();
      expect(text).toContain("#REF!");
      expect(text).not.toMatch(/7123|8612/);
    }
    await save(request, source, 2, [formula(0, 0, '=IMPORTRANGE("' + dest + '","A1")')]);
    expect((await get(dest, false))["0:0"].value.code).toBe("invalidReference");
    expect((await request.delete(s)).ok()).toBe(true);
    await expect(cell(page, 0, 1)).toHaveText("#REF!", { timeout: 14000 });
    expect((await (await request.get(d + "/snapshot")).json()).artifact.revision).toBe(2);
  } finally {
    await peer.close();
  }
});

test("跨文件引用扩展滚动范围，查找、索引和维度函数直接读取源区域", async ({ page, request }) => {
  test.setTimeout(90000);
  const source = await create(request, "远端稀疏表格");
  const dest = await create(request, "查询出库记录");
  await save(request, source, 1, [
    value(0, 0, "库存"),
    value(0, 1, "单价"),
    value(1, 0, "键盘"),
    value(1, 1, 153),
    value(1499, 0, "末行货物"),
  ]);
  const block = 'IMPORTRANGE("' + source + '","A1:B2")';
  await save(request, dest, 1, [
    formula(0, 0, '=IMPORTRANGE("' + source + '","A1:A1500")'),
    formula(0, 1, '=VLOOKUP("键盘",' + block + ",2)"),
    formula(0, 2, '=HLOOKUP("单价",' + block + ",2)"),
    formula(0, 3, "=INDEX(" + block + ",2,1)"),
    formula(0, 4, "=ROWS(" + block + ")+COLUMNS(" + block + ")"),
    formula(0, 5, "=A1500"),
  ]);
  const d = root(dest);
  const res = await request.get(d + windowPath);
  const { data } = await res.json();
  expect(data.spillExtent).toEqual({ rows: 1500, columns: 1 });
  expect(data.cells.length).toBeLessThan(20);
  expect(data.values["1499:0"]).toBeUndefined();
  await page.goto("/?doc=" + dest);
  for (const [i, t] of ["库存", "153", "153", "键盘", "4", "末行货物"].entries())
    await expect(cell(page, 0, i)).toHaveText(t);
  const viewport = page.locator(".ss-grid__viewport");
  await viewport.evaluate((el) => (el.scrollTop = el.scrollHeight));
  await expect(cell(page, 1499, 0)).toHaveText("末行货物");
  expect((await (await request.get(d + "/snapshot")).json()).artifact.payload.data.sheets[0].cells).toHaveLength(
    6,
  );
  if (process.env.OO_TRUST_USER_HEADER === "1" || process.env.SHEET_TEST_KEY) {
    expect((await request.put(d + "/collaborators/range-window-viewer", { data: { role: "viewer" } })).ok()).toBeTruthy();
    expect(
      (await request.put(root(source) + "/collaborators/range-window-viewer", { data: { role: "viewer" } })).ok(),
    ).toBeTruthy();
    const hidden = { startRow: 1499, endRow: 1499, startColumn: 0, endColumn: 0 };
    const p = await request.put(d + "/spreadsheet-protections", {
      data: {
        expectedVersion: 0,
        expectedRevision: 2,
        rules: [{ sheetId, range: hidden, defaultAccess: "hidden", members: {} }],
      },
    });
    expect(p.ok(), await p.text()).toBe(true);
    const projected = await request.get(d + windowPath, { headers: process.env.SHEET_TEST_KEY ? sheetHeaders("range-window-viewer") : { "x-oo-user": "range-window-viewer" } });
    const restricted = (await projected.json()).data;
    expect(restricted.spillExtent).toBeUndefined();
    expect(restricted.values["0:0"].value.code).toBe("invalidReference");
    expect(restricted.values["0:1"].value).toBe(153);
    expect(JSON.stringify(restricted)).not.toContain("末行货物");
  }
});

test("跨表公式跟随中文工作表改名、导出、删除与撤销", async ({ page, request }) => {
  const id = await create(request, "跨表核对");
  await save(request, id, 1, [
    { type: "createSheet", id: "detail", name: "明细表" },
    { ...value(0, 0, 21), sheetId: "detail" },
    { ...value(1, 0, 22), sheetId: "detail" },
    formula(0, 0, "=SUM(明细表!$A$1:A2)"),
    formula(0, 1, '=IFERROR(明细表!A1,"明细表!A1")'),
  ]);
  const current = async () => (await (await request.get(root(id) + "/snapshot")).json()).artifact;
  const action = async (name: string) => {
    await page.locator(".ss__sheet-tab").last().click({ button: "right" });
    await page.getByRole("menuitem", { name, exact: true }).click();
  };
  await page.goto("/?doc=" + id);
  await expect(cell(page, 0, 0)).toHaveText("43");
  const initial = await current();
  await action("重命名工作表");
  const input = page.locator(".ss__sheet-rename");
  await input.fill("Q1 O'Brien");
  await input.press("Enter");
  await expect.poll(async () => (await current()).revision).toBe(3);
  const renamed = await current();
  const formulas = renamed.payload.data.sheets[0].cells;
  expect(formulas[0].formula).toBe("=SUM('Q1 O''Brien'!$A$1:A2)");
  expect(formulas[1].formula).toBe(`=IFERROR('Q1 O''Brien'!A1,"明细表!A1")`);
  await expect(cell(page, 0, 0)).toHaveText("43");
  checkedControl("表格", "工作表操作", "重命名工作表");
  const result = page.waitForEvent("download");
  await action("导出本表 CSV");
  expect((await readFile(await (await result).path(), "utf8")).trim()).toMatch(/^21\r?\n22$/);
  checkedControl("表格", "工作表操作", "导出本表 CSV");
  const file = await request.get(root(id) + "/export/xlsx");
  const [summary, detail] = await readXlsxSheets(request, await file.body());
  expect(detail.name).toBe("Q1 O'Brien");
  expect(summary.cells[0]).toMatchObject({ value: 43, formula: formulas[0].formula });
  await action("删除工作表");
  await expect.poll(async () => (await current()).revision).toBe(4);
  await expect(cell(page, 0, 0)).toHaveText("#REF!");
  await expect(cell(page, 0, 1)).toHaveText("明细表!A1");
  checkedControl("表格", "工作表操作", "删除工作表");
  for (const [i, original] of [renamed, initial].entries()) {
    await page.getByTitle("撤销", { exact: true }).click();
    await expect.poll(async () => (await current()).revision).toBe(i + 5);
    expect((await current()).payload).toEqual(original.payload);
    await expect(cell(page, 0, 0)).toHaveText("43");
  }
  await page.reload();
  await expect(cell(page, 0, 0)).toHaveText("43");
});

test("单元格动态切换来源与命名区域、整行引用，撤销来源授权后清除展开和导出", async ({ page, request, browser }) => {
  test.skip(!process.env.SHEET_TEST_KEY, "需要独立测试账号");
  test.setTimeout(90000);
  const east = await create(request, "东部业绩");
  const west = await create(request, "西部业绩");
  const dest = await create(request, "分区取数");
  const region = { name: "业绩", scopeSheetId: null, sheetId,
    range: { startRow: 0, endRow: 0, startColumn: 0, endColumn: 1 } };
  for (const [id, amount] of [[east, 8914], [west, 5327]] as const) {
    await save(request, id, 1, [
      value(0, 0, amount), value(0, 1, 10), value(0, 2, amount + 3),
      { type: "editNamedRange", before: null, after: region },
    ]);
  }
  await save(request, dest, 1, [
    value(0, 7, east), value(1, 7, "业绩"),
    formula(0, 0, '=IMPORTRANGE(CONCAT("?doc=",H1),H2)'),
    formula(2, 0, '=SUM(IMPORTRANGE(H1,H2))'),
  ]);
  const user = "range-window-viewer";
  for (const id of [east, west, dest]) {
    expect((await request.put(root(id) + "/collaborators/" + user, { data: { role: "viewer" } })).ok()).toBeTruthy();
  }
  const peer = await browser.newPage(sheetSession(user));
  const read = async (valuesOnly: boolean) => {
    const res = await request.get(root(dest) + "/export/xlsx" + (valuesOnly ? "?valuesOnly=true" : ""),
      { headers: sheetHeaders(user) });
    expect(res.ok()).toBeTruthy();
    const [sheet] = await readXlsxSheets(request, await res.body());
    return sheet.cells.filter(c => c.column < 7);
  };
  const update = async (row: number, text: string) => {
    await cell(page, row, 7).dblclick();
    const editor = page.locator("input.ss-grid__editor");
    await editor.fill(text);
    const tx = page.waitForResponse(r => r.url().endsWith("/" + dest + "/transactions"));
    await editor.press("Enter");
    expect((await tx).ok()).toBeTruthy();
  };
  try {
    await page.goto("/?doc=" + dest);
    await peer.goto("/?doc=" + dest + "&shared=1");
    await expect(cell(peer, 2, 0)).toHaveText("8924");
    await update(0, west);
    await expect(cell(peer, 0, 0)).toHaveText("5327", { timeout: 15000 });
    await expect(cell(peer, 2, 0)).toHaveText("5337");
    await update(1, "1:1");
    await expect(cell(peer, 0, 2)).toHaveText("5330", { timeout: 15000 });
    await expect(cell(peer, 2, 0)).toHaveText("10667");
    expect((await read(true)).map(c => c.value)).toEqual([5327, 10, 5330, 10667]);
    const raw = await read(false);
    expect(raw).toHaveLength(2);
    expect(raw.every(c => c.formula?.includes("IMPORTRANGE") && c.value == null)).toBeTruthy();
    await update(1, "业绩");
    await expect(cell(peer, 0, 2)).toHaveText("", { timeout: 15000 });
    await expect(cell(peer, 2, 0)).toHaveText("5337");
    expect((await request.delete(root(west) + "/collaborators/" + user)).ok()).toBeTruthy();
    await expect(cell(peer, 0, 0)).toHaveText("#REF!", { timeout: 15000 });
    await expect(cell(peer, 0, 1)).toHaveText("");
    await expect(cell(peer, 2, 0)).toHaveText("#REF!");
    expect((await read(true)).map(c => c.value)).toEqual(["#REF!", "#REF!"]);
    await expect(cell(page, 0, 0)).toHaveText("5327");
    await update(0, east);
    await expect(cell(peer, 2, 0)).toHaveText("8924", { timeout: 15000 });
  } finally { await peer.close(); }
});

test("整行授权覆盖未使用的末列，名称隐藏时仍能单独读取获准的地址", async ({ request }) => {
  test.skip(!process.env.SHEET_TEST_KEY, "需要独立测试账号");
  const source = await create(request, "权限来源");
  const dest = await create(request, "范围检查");
  await save(request, source, 1, [
    value(0, 0, 4801), value(0, 1, 1637),
    { type: "editNamedRange", before: null, after: {
      name: "指标", scopeSheetId: null, sheetId, range: { startRow: 0, endRow: 0, startColumn: 0, endColumn: 1 },
    } },
  ]);
  await save(request, dest, 1, [
    formula(0, 0, '=IMPORTRANGE("' + source + '","1:1")'),
    formula(1, 0, '=IMPORTRANGE("' + source + '","指标")'),
    formula(2, 0, '=IMPORTRANGE("' + source + '","A1")'),
  ]);
  const viewer = "range-window-viewer";
  for (const id of [source, dest]) {
    expect((await request.put(root(id) + "/collaborators/" + viewer, { data: { role: "viewer" } })).ok()).toBeTruthy();
  }
  const get = async (asViewer: boolean) => {
    const res = await request.get(root(dest) + windowPath, asViewer ? { headers: sheetHeaders(viewer) } : {});
    expect(res.ok()).toBeTruthy();
    return (await res.json()).data.values;
  };
  const full = await get(true);
  expect(full["0:1"].value).toBe(1637);
  expect(full["1:1"].value).toBe(1637);
  const restrict = async (version: number, hidden: boolean) => {
    const res = await request.put(root(source) + "/spreadsheet-protections", { data: {
      expectedRevision: 2, expectedVersion: version, rules: hidden ? [
        { sheetId, range: { startRow: 0, endRow: 0, startColumn: 16383, endColumn: 16383 }, defaultAccess: "hidden", members: {} },
      ] : [],
    } });
    expect(res.ok(), await res.text()).toBeTruthy();
  };
  await restrict(0, true);
  const limited = await get(true);
  for (const row of [0, 1]) {
    expect(limited[row + ":0"].value.code).toBe("invalidReference");
    expect(limited[row + ":1"]).toBeUndefined();
  }
  expect(limited["2:0"].value).toBe(4801);
  expect(await get(false)).toEqual(full);
  await restrict(1, false);
  expect(await get(true)).toEqual(full);
});
